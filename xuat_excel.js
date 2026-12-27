// Tạo file Excel (.xlsx) của 1 phiếu cân ngay trên máy, không cần mạng, không thư viện ngoài.
// Tab "PHIẾU CÂN" cho người xem; tab "DU_LIEU_MAY" giữ nguyên dữ liệu gốc để máy đọc.
(function (goc) {
  'use strict';
  /** Phiếu có đủ mọi thứ cho vào và đúng 1 khối ra: trả {ra, vao}. Tên dòng lấy từ dữ liệu đã khoá, không ghi ở đây. */
  function khoiCua(phieu) {
    var vao = [], khac = [], hai = false;
    phieu.muc.forEach(function (m) { if (/^2\./.test(m.nhom)) hai = true; m.dong.forEach(function (d) { if (d.kieu === 'gram3') (/^1\./.test(m.nhom) ? vao : khac).push(d.id); }); });
    return !hai && vao.length && khac.length === 1 && /^khoi_/.test(khac[0]) ? { ra: khac[0], vao: vao } : null;
  }
  var DUNG_SAI_KHOI = 0.003;                          // khối ra nặng hơn tổng cho vào quá 0,3% mới báo (trừ sai số vạch cân)
  var COT = ['A', 'B', 'C', 'D', 'E', 'F', 'G'];

  function vn(n) { return (Math.round(n * 1000) / 1000).toLocaleString('vi-VN', { maximumFractionDigits: 3 }); }
  function du3(a) { return !!a && a.length >= 3 && [0, 1, 2].every(function (i) { return typeof a[i] === 'number' && isFinite(a[i]); }); }

  /** Cảnh báo nhập nhầm ô vật chuẩn: [vạch, khối lượng chuẩn, cân đọc]. */
  function canhVatChuan(a) {
    return du3(a) && a[1] < a[0] * 100 ? 'Cảnh báo: ô giữa phải là khối lượng vật chuẩn (ví dụ 500), không phải vạch cân. Đang ghi ' + vn(a[1]) + ' g nên chưa thử được cân.' : '';
  }
  /** lay(id) trả mảng 3 số, hoặc null nếu "Không dùng", undefined nếu còn thiếu. */
  function tongVao(phieu, lay) {
    var k = khoiCua(phieu); if (!k) return null;
    var t = [0, 0, 0];
    for (var j = 0; j < k.vao.length; j++) { var a = lay(k.vao[j]); if (a === null) continue; if (!du3(a)) return null; for (var i = 0; i < 3; i++) t[i] += a[i]; }
    return t.map(function (x) { return Math.round(x * 1000) / 1000; });
  }
  function canhKhoi(phieu, lay) {
    var t = tongVao(phieu, lay); if (!t) return '';
    var ra = lay(khoiCua(phieu).ra); if (!du3(ra)) return '';
    var s = [0, 1, 2].filter(function (i) { return ra[i] > t[i] * (1 + DUNG_SAI_KHOI); });
    return s.length ? 'Cảnh báo: khối ra nặng hơn tổng cho vào ở ' + s.map(function (i) { return 'mẻ ' + (i + 1) + ' (' + vn(ra[i]) + ' > ' + vn(t[i]) + ' g)'; }).join(', ') + '. Kiểm tra lại số.' : '';
  }

  // ---------- zip không nén ----------
  var BANG = (function () { var t = []; for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = BANG[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function zip(tep) {
    var enc = new TextEncoder(), khuc = [], muc = [], vi = 0;
    function so(ds) { var b = []; ds.forEach(function (x) { for (var i = 0; i < x[1]; i++) b.push((x[0] >>> (8 * i)) & 255); }); return new Uint8Array(b); }
    function them(b) { khuc.push(b); vi += b.length; }
    tep.forEach(function (t) {
      var ten = enc.encode(t[0]), nd = enc.encode(t[1]), c = crc(nd), o = vi;
      var chung = [[20, 2], [0x0800, 2], [0, 2], [0, 2], [0x21, 2], [c, 4], [nd.length, 4], [nd.length, 4], [ten.length, 2], [0, 2]];
      them(so([[0x04034b50, 4]].concat(chung))); them(ten); them(nd);
      muc.push([so([[0x02014b50, 4], [20, 2]].concat(chung, [[0, 2], [0, 2], [0, 2], [0, 4], [o, 4]])), ten]);
    });
    var dau = vi; muc.forEach(function (m) { them(m[0]); them(m[1]); });
    them(so([[0x06054b50, 4], [0, 2], [0, 2], [tep.length, 2], [tep.length, 2], [vi - dau, 4], [dau, 4], [0, 2]]));
    var ra = new Uint8Array(vi), p = 0; khuc.forEach(function (b) { ra.set(b, p); p += b.length; }); return ra;
  }

  // ---------- nội dung ----------
  function x(s) { return String(s == null ? '' : s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  // kiểu ô: 0 thường · 1 tiêu đề · 2 đầu bảng · 3 nhóm · 4 nhãn · 5 số nguyên · 6 số lẻ · 7 phần trăm · 8 chữ có viền · 9 cảnh báo · 10 đạt · 11 nhãn đậm · 12 tổng nguyên · 13 tổng lẻ · 14 ghi chú nhỏ
  var F = function (co, dam, mau) { return '<font>' + (dam ? '<b/>' : '') + '<sz val="' + co + '"/><color rgb="FF' + mau + '"/><name val="Arial"/><family val="2"/></font>'; };
  var N = function (m) { return '<fill><patternFill patternType="solid"><fgColor rgb="FF' + m + '"/><bgColor indexed="64"/></patternFill></fill>'; };
  var X = function (nf, f, n, b, ngang) { return '<xf numFmtId="' + nf + '" fontId="' + f + '" fillId="' + n + '" borderId="' + b + '" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="' + ngang + '" vertical="center" wrapText="1"/></xf>'; };
  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="2"><numFmt numFmtId="164" formatCode="0.0##"/><numFmt numFmtId="165" formatCode="0.0%"/></numFmts>' +
    '<fonts count="6">' + F(11, 0, '1F2933') + F(16, 1, '7B1E26') + F(11, 1, 'FFFFFF') + F(11, 1, '1F2933') + F(11, 1, 'B51F2A') + F(9, 0, '606060') + '</fonts>' +
    '<fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + N('7B1E26') + N('4B2E1F') + N('FFF7E8') + N('FCE4D6') + N('E2EBCF') + N('FFF2CC') + '</fills>' +
    '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + ['left', 'right', 'top', 'bottom'].map(function (c) { return '<' + c + ' style="thin"><color rgb="FFC9B99F"/></' + c + '>'; }).join('') + '<diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="15">' +
    [X(0, 0, 0, 0, 'left'), X(0, 1, 0, 0, 'left'), X(0, 2, 2, 1, 'center'), X(0, 2, 3, 1, 'left'), X(0, 0, 4, 1, 'left'), X(1, 0, 0, 1, 'right'), X(164, 0, 0, 1, 'right'), X(165, 0, 0, 1, 'right'), X(0, 0, 0, 1, 'left'),
     X(0, 4, 5, 1, 'left'), X(0, 3, 6, 1, 'left'), X(0, 3, 4, 1, 'left'), X(1, 3, 7, 1, 'right'), X(164, 3, 7, 1, 'right'), X(0, 5, 0, 0, 'left')].join('') +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  function trang(cot, dong, gop, them) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols>' +
      cot.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols><sheetData>' +
      dong.map(function (d, i) {
        return '<row r="' + (i + 1) + '" ht="' + (d.cao || 18) + '" customHeight="1">' + d.o.map(function (c, j) {
          if (!c) return ''; var r = COT[j] + (i + 1), s = ' s="' + c[1] + '"';
          return c[0] === '' || c[0] == null ? '<c r="' + r + '"' + s + '/>' : typeof c[0] === 'number' ? '<c r="' + r + '"' + s + '><v>' + c[0] + '</v></c>' : '<c r="' + r + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + x(c[0]) + '</t></is></c>';
        }).join('') + '</row>';
      }).join('') + '</sheetData>' + (gop.length ? '<mergeCells count="' + gop.length + '">' + gop.map(function (g) { return '<mergeCell ref="' + g + '"/>'; }).join('') + '</mergeCells>' : '') +
      '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="' + them + '" fitToWidth="1" fitToHeight="1"/></worksheet>';
  }
  var cao = function (s, rong) { return Math.max(18, 4 + 15 * Math.ceil(String(s || '').length / rong)); };

  /** out: dữ liệu phiếu (như bản .json cũ); phieu: cấu trúc phiếu; tenKhu. Trả Uint8Array của file .xlsx */
  function tao(out, phieu, tenKhu) {
    var k = khoiCua(phieu), dong = [], gop = [], r = function (o, c) { dong.push({ o: o, cao: c }); return dong.length; };
    var ngang = function (tu, i) { gop.push(tu + i + ':G' + i); };
    var ngay = String(out.ngay).split('-').reverse().join('/'), gui = new Date(out.gui);
    var ds = []; phieu.muc.forEach(function (m) { m.dong.forEach(function (d) { ds.push(d); }); });
    var ba = ds.some(function (d) { return d.kieu === 'gram3' || d.kieu === 'so3'; }), canh = Object.keys(out.canh_bao || {});
    var lay = function (id) { return id in out.khong_dung ? null : (out.gia_tri[id] || {}).so; };
    ngang('A', r([['PHIẾU CÂN ĐỊNH MỨC: ' + out.mon, 1]], 30));
    [['Phiếu', phieu.ten], ['Khu', tenKhu], ['Ngày cân', ngay + ' · ' + (out.luot === 'L' ? 'Cân lại' : 'Lượt ' + out.luot)], ['Người cân', out.nguoi_can], ['Người ghi', out.nguoi_ghi],
     ['Gửi lúc', isNaN(gui) ? '' : gui.toLocaleString('vi-VN', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit', year: 'numeric' })]]
      .forEach(function (h) { ngang('B', r([[h[0], 11], [h[1], 8], ['', 8], ['', 8], ['', 8], ['', 8], ['', 8]])); });
    var tb = canh.length ? 'CÓ ' + canh.length + ' CẢNH BÁO: xem các dòng tô cam bên dưới' : 'Không có cảnh báo';
    ngang('A', r([tb, '', '', '', '', '', ''].map(function (v) { return [v, canh.length ? 9 : 10]; }), 22)); r([]);
    r((ba ? ['Nội dung', 'Mẻ 1', 'Mẻ 2', 'Mẻ 3', 'Trung bình', 'Lệch 3 mẻ', 'Ghi chú, cảnh báo'] : ['Nội dung', 'Số ghi', '', '', '', '', 'Ghi chú, cảnh báo']).map(function (v) { return [v, 2]; }), 24);
    var so = function (n, tong) { return typeof n === 'number' && isFinite(n) ? [n, (Number.isInteger(n) ? 5 : 6) + (tong ? 7 : 0)] : ['', 8]; };
    var dongSo = function (nhan, a, gc, la, tong) {
      var o = [[nhan, tong ? 11 : 4], so(a[0], tong), ['', 8], ['', 8], ['', 8], ['', 8], [gc, la ? 9 : 8]];
      if (a.length >= 3 && du3(a)) { var tbn = (a[0] + a[1] + a[2]) / 3, le = tbn >= 100 ? 10 : 1000; tbn = Math.round(tbn * le) / le; var mn = Math.min(a[0], a[1], a[2]), mx = Math.max(a[0], a[1], a[2]);
        o[2] = so(a[1], tong); o[3] = so(a[2], tong); o[4] = so(tbn, tong); if (mn > 0) o[5] = [Math.round((mx - mn) / mn * 10000) / 10000, 7]; }
      else if (a.length > 1) { o[2] = so(a[1], tong); o[3] = so(a[2], tong); }
      r(o, Math.max(cao(nhan, 38), cao(gc, 40)));
    };
    phieu.muc.forEach(function (m) {
      ngang('A', r([m.nhom, '', '', '', '', '', ''].map(function (v) { return [v, 3]; }), 20));
      m.dong.forEach(function (d) {
        var g = out.gia_tri[d.id] || {}, a = g.so || [], c = (out.canh_bao || {})[d.id] || '';
        if (d.id in out.khong_dung) { dongSo(d.nhan, [], 'Không dùng: ' + out.khong_dung[d.id], false); return; }
        if (d.kieu === 'vat_chuan') { dongSo('Vạch nhỏ nhất của cân (g)', [a[0]], '', false); dongSo('Khối lượng vật chuẩn (g)', [a[1]], c, !!c); dongSo('Cân đọc (g)', [a[2]], '', false); return; }
        if (/^(gram|so)[13]$/.test(d.kieu)) {
          if (k && k.ra === d.id) { var t = tongVao(phieu, lay); if (t) dongSo('Tổng cho vào (máy tự cộng)', t, '', false, true); }
          dongSo(d.nhan, a, c, !!c); return;
        }
        var v = (g.nhap || [])[0] || ''; ngang('B', r([[d.nhan, 4], [v, 8], ['', 8], ['', 8], ['', 8], ['', 8], ['', 8]], Math.max(cao(d.nhan, 38), cao(v, 75))));
      });
    });
    r([]); ngang('A', r([['Khối lượng tính bằng gram. Số sai thì sửa trong công cụ "Nhập cân" rồi gửi lại; sửa trong file này không làm đổi số máy tính.', 14]], 20));
    var goc = JSON.stringify(out), may = [{ o: [['Tab này để máy đọc. Không sửa, không xoá.', 9]] }, { o: [['HN_CAN_1', 0]] }];
    for (var i = 0; i < goc.length; i += 30000) may.push({ o: [[goc.slice(i, i + 30000), 0]] });
    var R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', G = 'http://schemas.openxmlformats.org/package/2006/', D = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', S = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
    return zip([
      ['[Content_Types].xml', D + '<Types xmlns="' + G + 'content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' + S + 'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + S + 'worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="' + S + 'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="' + S + 'styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'],
      ['_rels/.rels', D + '<Relationships xmlns="' + G + 'relationships"><Relationship Id="rId1" Type="' + R + '/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="' + G + 'relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'],
      ['docProps/core.xml', D + '<cp:coreProperties xmlns:cp="' + G + 'metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>' + x('Phiếu cân ' + out.mon + ' ' + ngay) + '</dc:title><dc:creator>Phòng Tài chính - Kế toán</dc:creator></cp:coreProperties>'],
      ['xl/workbook.xml', D + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + R + '"><sheets><sheet name="PHIẾU CÂN" sheetId="1" r:id="rId1"/><sheet name="DU_LIEU_MAY" sheetId="2" r:id="rId2"/></sheets></workbook>'],
      ['xl/_rels/workbook.xml.rels', D + '<Relationships xmlns="' + G + 'relationships"><Relationship Id="rId1" Type="' + R + '/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' + R + '/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="' + R + '/styles" Target="styles.xml"/></Relationships>'],
      ['xl/styles.xml', STYLES],
      ['xl/worksheets/sheet1.xml', trang([40, 11, 11, 11, 12, 11, 42], dong, gop, 'portrait')],
      ['xl/worksheets/sheet2.xml', trang([90], may, [], 'portrait')]
    ]);
  }
  goc.HNX = { tao: tao, canhVatChuan: canhVatChuan, canhKhoi: canhKhoi, khoiCua: khoiCua, MIME: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' };
  if (typeof module !== 'undefined') module.exports = goc.HNX;
})(typeof window !== 'undefined' ? window : globalThis);
