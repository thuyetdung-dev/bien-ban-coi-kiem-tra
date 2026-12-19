/*
 * Biên bản coi kiểm tra – phần lõi
 * ---------------------------------
 * Đọc file phân công coi kiểm tra (PCCT), đọc danh sách học sinh hòa nhập,
 * phân công tự động và dựng file Word biên bản.
 * Không đụng tới giao diện; cần hai thư viện toàn cục: XLSX (SheetJS) và docx.
 * Mọi xử lý diễn ra trên máy người dùng.
 */
var BB = (function () {
  'use strict';

  const norm = s =>
    String(s == null ? '' : s)
      .replace(/\s+/g, ' ')
      .trim();
  const low = s => norm(s).toLowerCase();
  const DAYS = ['Chủ nhật', 'Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy'];

  /** Lỗi có lời giải thích dễ hiểu cho giáo viên. */
  class UserError extends Error {
    constructor(message, hint) {
      super(message);
      this.name = 'UserError';
      this.hint = hint || '';
    }
  }

  /** Mở workbook Excel; báo lỗi dễ hiểu nếu tệp không đọc được. */
  function readWorkbook(arrayBuffer, opts) {
    let wb;
    try {
      wb = XLSX.read(arrayBuffer, Object.assign({ type: 'array' }, opts));
    } catch (e) {
      if (/password/i.test(String(e && e.message)))
        throw new UserError('File Excel đang đặt mật khẩu nên trang không mở được.', 'Thầy cô mở file bằng Excel, bỏ mật khẩu rồi lưu lại và tải lên.');
      throw new UserError('Không mở được file này.', 'File có thể bị hỏng hoặc không phải file Excel. Thầy cô mở bằng Excel, chọn Lưu thành định dạng .xlsx rồi tải lên lại.');
    }
    if (!wb || !wb.SheetNames || !wb.SheetNames.length) throw new UserError('File không có trang tính nào.', 'Thầy cô kiểm tra lại file Excel.');
    return wb;
  }
  const sheetRows = (wb, sn) => XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null });

  function toDate(v) {
    if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    if (typeof v === 'number' && v > 30000 && v < 80000) {
      const d = XLSX.SSF.parse_date_code(v);
      return new Date(d.y, d.m - 1, d.d);
    }
    if (typeof v === 'string') {
      const m = v.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
      if (m) {
        const day = Number(m[1]), month = Number(m[2]), year = Number(m[3]);
        const date = new Date(year, month - 1, day);
        if (date.getFullYear() === year && date.getMonth() === month - 1 && date.getDate() === day) return date;
      }
    }
    return null;
  }

  /* ---------- Đọc file PCCT ---------- */
  // Mức độ "gần đúng" của từng lý do, để báo lý do sát nhất khi không sheet nào đọc được.
  const PCCT_ERRORS = {
    noHeader: [1, 'Không thấy bảng phân công coi kiểm tra trong file.', 'File phân công cần có hàng tiêu đề với cột "Họ và tên giáo viên" và cột "Bộ môn". Có thể thầy cô đã chọn nhầm file.'],
    noSession: [2, 'Đã thấy cột "Họ và tên" nhưng không thấy hàng ghi buổi "Sáng" / "Chiều".', 'Ngay dưới hàng tiêu đề (trong khoảng 5 hàng) cần có hàng ghi "Sáng", "Chiều" cho từng ngày. Nếu đây là danh sách học sinh hòa nhập, thầy cô tải ở ô "Danh sách học sinh hòa nhập" phía dưới.'],
    noTeacher: [3, 'Đã thấy các buổi Sáng / Chiều nhưng chưa có giáo viên nào được phân công.', 'Mỗi giáo viên cần có số thứ tự ở cột STT và được đánh dấu (X hoặc ĐH-GS) ở các buổi coi kiểm tra.'],
  };

  function parse(arrayBuffer) {
    const wb = readWorkbook(arrayBuffer, { cellDates: false });
    let best = null,
      why = 'noHeader';
    for (const sn of wb.SheetNames) {
      let r;
      try {
        r = parseRows(sheetRows(wb, sn));
      } catch (e) {
        continue;
      }
      if (r && r.error) {
        if (PCCT_ERRORS[r.error][0] > PCCT_ERRORS[why][0]) why = r.error;
        continue;
      }
      if (r && (!best || r.teachers.length > best.teachers.length)) best = r;
    }
    if (!best) throw new UserError(PCCT_ERRORS[why][1], PCCT_ERRORS[why][2]);
    return best;
  }

  function parseRows(rows) {
    let hr = -1,
      nameCol = -1,
      subjCol = -1,
      sttCol = 0;
    for (let r = 0; r < Math.min(rows.length, 40) && hr < 0; r++) {
      (rows[r] || []).forEach((v, c) => {
        if (/họ\s*(và)?\s*tên/i.test(norm(v)) && nameCol < 0) {
          hr = r;
          nameCol = c;
        }
      });
    }
    if (hr < 0) return { error: 'noHeader' };
    rows[hr].forEach((v, c) => {
      if (/môn/i.test(norm(v)) && c !== nameCol && subjCol < 0) subjCol = c;
      if (/^stt$/i.test(norm(v))) sttCol = c;
    });
    // hàng buổi
    let sr = -1;
    for (let r = hr; r < hr + 6 && r < rows.length; r++) {
      if ((rows[r] || []).some(v => /^(sáng|chiều)$/i.test(norm(v)))) {
        sr = r;
        break;
      }
    }
    if (sr < 0) return { error: 'noSession' };
    const ses = [];
    rows[sr].forEach((v, c) => {
      if (/^(sáng|chiều)$/i.test(norm(v))) ses.push({ col: c, buoi: /^s/i.test(norm(v)) ? 'Sáng' : 'Chiều' });
    });
    // ngày + thứ: nhìn trái gần nhất ở các hàng giữa hr..sr
    for (const s of ses) {
      for (let r = hr; r < sr; r++) {
        for (let c = s.col; c >= Math.max(0, s.col - 3); c--) {
          const v = (rows[r] || [])[c];
          const d = toDate(v);
          if (d && !s.date) {
            s.date = d;
            break;
          }
          if (/^thứ|chủ nhật/i.test(norm(v)) && !s.thu) {
            s.thu = norm(v);
            break;
          }
        }
      }
    }
    // dữ liệu
    const teachers = [];
    let r = sr + 1,
      khoiRow = null;
    for (; r < rows.length; r++) {
      const row = rows[r] || [];
      const n = norm(row[nameCol]);
      if (!n) {
        if (row.some(v => /^K\s*\d{1,2}$/i.test(norm(v)))) {
          khoiRow = row;
          break;
        }
        continue;
      }
      if (/^(tổng|cộng)/i.test(n)) continue;
      const stt = row[sttCol];
      if (stt == null || isNaN(+stt)) {
        if (teachers.length) {
          /* ghi chú cuối bảng */ break;
        }
        continue;
      }
      const mark = {};
      for (const s of ses) {
        const v = norm(row[s.col]);
        if (v) mark[s.col] = v;
      }
      // Nhóm điều hành – trực đề (tổ trưởng chuyên môn): có ô ĐH-GS hoặc ô ghi "Trực đề" ở bất kỳ buổi nào
      teachers.push({ name: n, to: norm(row[subjCol]), mark, dhGroup: Object.values(mark).some(v => /đh|điều hành|trực\s*đề/i.test(v)) });
    }
    {
      let lastDh = -1;
      teachers.forEach((t, i) => {
        if (t.dhGroup) lastDh = i;
      });
      teachers.forEach((t, i) => {
        t.dhGroup = i <= lastDh;
      });
    }
    if (!khoiRow)
      for (; r < rows.length; r++) {
        const row = rows[r] || [];
        if (row.some(v => /^K\s*\d{1,2}$/i.test(norm(v)))) {
          khoiRow = row;
          break;
        }
      }
    for (const s of ses) {
      const k = khoiRow ? norm(khoiRow[s.col]).match(/\d{1,2}/) : null;
      s.khoi = k ? k[0] : '';
      s.list = teachers.filter(t => t.mark[s.col]).map(t => ({ name: t.name, to: t.to, v: t.mark[s.col], dhGroup: t.dhGroup }));
      s.dh = s.list.filter(t => /đh|điều hành/i.test(t.v)).map(t => t.name);
      s.id = s.col;
      s.label = `${s.thu || (s.date ? DAYS[s.date.getDay()] : '')}${s.date ? ' ' + fmtShort(s.date) : ''} – ${s.buoi}${s.khoi ? ' – Khối ' + s.khoi : ''}`;
    }
    // tiêu đề kỳ kiểm tra
    let ky = '';
    for (let i = 0; i < hr; i++)
      for (const v of rows[i] || []) {
        const m = norm(v).match(/kiểm tra\s+(.*?học kỳ\s+[IVX12]+).*?năm học\s*(\d{4})\s*[-–]\s*(\d{4})/i);
        if (m && !ky) ky = cap(m[1]) + ' – Năm học ' + m[2] + ' – ' + m[3];
      }
    if (!ses.some(s => s.list.length)) return { error: 'noTeacher' };
    return {
      group: teachers.filter(t => t.dhGroup).map(t => t.name),
      teachers,
      sessions: ses.filter(s => s.list.length),
      ky: ky || 'Cuối học kỳ I – Năm học 2026 – 2027',
    };
  }
  const cap = s => {
    s = low(s);
    return s.charAt(0).toUpperCase() + s.slice(1).replace(/học kỳ (i+|v|\d)/i, (a, b) => 'học kỳ ' + b.toUpperCase());
  };
  const fmtShort = d => `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
  const fmtLong = d =>
    `ngày ${String(d.getDate()).padStart(2, '0')} tháng ${String(d.getMonth() + 1).padStart(2, '0')} năm ${d.getFullYear()}`;

  /* ---------- Đọc file danh sách học sinh hòa nhập ---------- */
  function parseHSHN(arrayBuffer) {
    const wb = readWorkbook(arrayBuffer);
    let best = [],
      sawName = false;
    for (const sn of wb.SheetNames) {
      const rows = sheetRows(wb, sn);
      let hr = -1,
        nameC = -1,
        lopC = -1,
        gvC = -1,
        monC = -1;
      for (let r = 0; r < Math.min(rows.length, 30); r++) {
        (rows[r] || []).forEach((v, c) => {
          const x = low(v);
          if (!x || x.length > 45 || /^danh sách|^\(/.test(x)) return;
          if (nameC < 0 && /(họ.*tên.*học sinh|học sinh hòa nhập|họ và tên hs|^họ và tên$|^họ tên$)/.test(x)) {
            nameC = c;
            hr = r;
          }
          if (lopC < 0 && /^lớp/.test(x)) lopC = c;
          if (gvC < 0 && /giáo viên/.test(x)) gvC = c;
          if (monC < 0 && /^môn/.test(x)) monC = c;
        });
      }
      if (nameC >= 0) sawName = true;
      if (nameC < 0 || lopC < 0) continue;
      const out = [];
      let cur = null;
      for (let r = hr + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        const n = norm(row[nameC]);
        if (n && !/^(họ|học sinh|stt)/i.test(n)) {
          const lop = norm(row[lopC]);
          if (!/^\d{1,2}/.test(lop)) continue;
          cur = { name: n, lop, gv: {} };
          out.push(cur);
        }
        if (cur && gvC >= 0 && monC >= 0 && row[gvC] && row[monC]) {
          const k = subjKey(row[monC]);
          if (!cur.gv[k]) cur.gv[k] = norm(row[gvC]);
        }
      }
      if (out.length > best.length) best = out;
    }
    if (!best.length)
      throw new UserError(
        sawName ? 'Đã thấy cột họ tên nhưng không có học sinh nào có lớp hợp lệ.' : 'Không thấy danh sách học sinh hòa nhập trong file.',
        sawName
          ? 'Cột "Lớp" cần ghi lớp bắt đầu bằng số khối, ví dụ 10A3, 12A11.'
          : 'File cần có cột "Họ và tên học sinh" và cột "Lớp". Có thể thầy cô đã chọn nhầm file phân công coi kiểm tra.',
      );
    return best;
  }

  /* ---------- Phân công tự động ---------- */
  const SUBJ = [
    ['t anh', 'Anh'],
    ['t. anh', 'Anh'],
    ['toán', 'Toán'],
    ['văn', 'Văn'],
    ['ngữ văn', 'Văn'],
    ['anh', 'Anh'],
    ['tiếng anh', 'Anh'],
    ['lý', 'Lý'],
    ['vật lý', 'Lý'],
    ['hóa', 'Hóa'],
    ['hoá', 'Hóa'],
    ['sinh', 'Sinh'],
    ['sử', 'Sử'],
    ['lịch sử', 'Sử'],
    ['địa', 'Địa'],
    ['tin', 'Tin'],
    ['gdkt', 'GDKT PL'],
    ['gdcd', 'GDKT PL'],
    ['công nghệ', 'CN'],
    ['cn', 'CN'],
  ];
  const subjKey = s => {
    const l = low(s);
    for (const [k, v] of SUBJ) if (l === k || l.startsWith(k + ' ') || l.startsWith(k)) return v;
    return norm(s);
  };
  const subjectId = subject => subject.ca ? 'ca_' + subject.ca : subjKey(subject.name);
  const SUPPORT = /gdtc|thể dục|gdqp|tin/i;

  function autoAssign(session, opt) {
    const subjects = opt.subjects.filter(s => norm(s.name));
    const list = session.list.map((t, i) => ({ ...t, idx: i, task: '' }));
    list.filter(t => /đh|điều hành/i.test(t.v)).forEach(t => (t.task = 'ĐH-GS'));
    // người thầy cô tự chọn làm hành lang / văn phòng (opt.pins: { tên: 'HL' | 'VP' })
    const pins = { ...(opt.pins || {}) };
    // TTCM (nhóm trực đề) luôn trực đề, không nhận lựa chọn hành lang / văn phòng
    list.filter(t => t.dhGroup).forEach(t => delete pins[t.name]);
    const hl = opt.hallways.slice();
    const pinHL = list.filter(t => !t.task && pins[t.name] === 'HL');
    pinHL.forEach(t => (t.task = hl.length ? hl.shift() : 'Hành lang'));
    list.filter(t => !t.task && pins[t.name] === 'VP').forEach(t => (t.task = 'Văn phòng'));
    let free = list.filter(t => !t.task);
    // trực đề: người thuộc nhóm điều hành (có ĐH-GS ở buổi khác) được đánh X ở buổi này
    const used = new Set();
    free
      .filter(x => x.dhGroup)
      .forEach(x => {
        const k = subjKey(x.to);
        const m = subjects.find(s => subjKey(s.name) === k && !used.has(k));
        if (m) {
          used.add(k);
          x.task = 'Trực đề ' + k;
        } else x.task = 'Trực đề';
      });
    free = free.filter(x => !x.task);
    for (let i = 0; i < (opt.extraTrucDe || 0); i++) {
      const t = free.find(x => !SUPPORT.test(x.to)) || free[0];
      if (!t) break;
      t.task = 'Trực đề';
      free = free.filter(x => x !== t);
    }
    // hành lang & văn phòng ưu tiên GDTC, Tin, GDQP (lấy từ cuối danh sách)
    const nRooms = Math.min(opt.rooms, free.length);
    let spare = free.length - nRooms; // số người dành cho HL/VP
    const reserve = [];
    const supp = free.filter(x => SUPPORT.test(x.to)).reverse();
    const other = free.filter(x => !SUPPORT.test(x.to)).reverse();
    while (reserve.length < spare) {
      const t = supp.shift() || other.shift();
      if (!t) break;
      reserve.push(t);
    }
    reserve.sort((a, b) => a.idx - b.idx);
    reserve.forEach((t, i) => (t.task = i < hl.length ? hl[i] : 'Văn phòng'));
    free = free.filter(x => !x.task);
    free.forEach((t, i) => (t.task = 'P.' + (i + 1)));
    return list;
  }

  // Hoán vị phòng coi giữa các môn trong cùng một buổi.
  // Xếp giám thị coi phòng theo số phòng; môn thứ s (0 = môn đầu) dời mỗi người đi s × d phòng theo vòng tròn,
  // với d = số phòng ÷ số môn (làm tròn xuống). Vì vậy không ai coi lại phòng đã coi ở môn khác trong buổi.
  const hvStep = (R, S) => (R >= S ? Math.floor(R / S) : 1);
  function rotateRooms(list, s, S) {
    const rt = list.filter(t => /^P\.\d+$/.test(t.task)).sort((a, b) => +a.task.slice(2) - +b.task.slice(2));
    const R = rt.length;
    if (!s || S < 2 || R < 2) return list.map(t => ({ ...t }));
    const off = (s * hvStep(R, S)) % R;
    const rooms = rt.map(t => t.task);
    const m = new Map(rt.map((t, j) => [t, rooms[(j + off) % R]]));
    return list.map(t => (m.has(t) ? { ...t, task: m.get(t) } : { ...t }));
  }

  function validate(list, rooms) {
    const w = [];
    const seen = {};
    list.forEach(t => {
      if (/^P\.\d+$/.test(t.task)) (seen[t.task] = seen[t.task] || []).push(t.name);
    });
    const miss = [];
    for (let i = 1; i <= rooms; i++) if (!seen['P.' + i]) miss.push('P.' + i);
    if (miss.length) w.push('Chưa có giáo viên coi: ' + miss.join(', '));
    for (const k in seen) if (seen[k].length > 1) w.push(`${k} đang có ${seen[k].length} giáo viên: ${seen[k].join(', ')}`);
    list.forEach(t => {
      if (!t.task) w.push(`${t.name} chưa có nhiệm vụ`);
    });
    return w;
  }

  function groupOf(task) {
    if (/^ĐH|^Trực đề/i.test(task)) return 0;
    if (/^P\.\d+$/.test(task)) return 1;
    return 2;
  }
  function ordered(list) {
    const key = t => {
      const g = groupOf(t.task);
      const p = /^P\.(\d+)$/.exec(t.task);
      return [g, g === 0 ? (/^ĐH/.test(t.task) ? 0 : /^Trực đề .+/.test(t.task) ? 1 : 2) : 0, p ? +p[1] : 0, t.idx];
    };
    return list.slice().sort((a, b) => {
      const x = key(a),
        y = key(b);
      for (let i = 0; i < 4; i++) if (x[i] !== y[i]) return x[i] - y[i];
      return 0;
    });
  }

  /* ---------- Word ---------- */
  function buildHandover(ctx, subjects, entries) {
    const { Document, Paragraph, Table, TableRow, TableCell, WidthType } = docx;
    const heading = text => new Paragraph({ text, heading: 'Heading2' });
    const row = (columns, header = false) => new TableRow({
      tableHeader: header,
      cantSplit: true,
      children: columns.map(text => new TableCell({ children: [new Paragraph(text)] })),
    });
    return new Document({
      creator: ctx.school,
      title: 'Bảng điều động giám thị',
      styles: { default: { document: { run: { font: 'Times New Roman', size: 22 } } } },
      sections: [{ children: [
        new Paragraph(ctx.school),
        heading('BẢNG ĐIỀU ĐỘNG GIÁM THỊ KHỐI 12'),
        new Paragraph(ctx.ky + ' · ' + ctx.buoi + ' ' + ctx.dateShort),
        new Paragraph('Điều hành: ' + ctx.dh + '    Thư ký: ' + ctx.tk),
        ...subjects.map(s => new Paragraph(s.label + ' – ' + s.name + ' (' + s.time + ')')),
        new Paragraph('Căn cứ kết quả bốc thăm. Giám thị ca 2 chờ tại văn phòng và lên phòng theo điều động. Giám thị chỉ gác ca 1 về văn phòng khi bàn giao xong.'),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [
            row(['Giám thị', ...subjects.map(s => s.label), 'Điều động'], true),
            ...entries.map(e => row([e.name, e.first, e.second, e.movement])),
          ],
        }),
      ] }],
    });
  }

  function buildDoc(ctx, subj) {
    const D = docx;
    const {
      Document,
      Paragraph,
      TextRun,
      Table,
      TableRow,
      TableCell,
      WidthType,
      AlignmentType,
      BorderStyle,
      ShadingType,
      VerticalAlign,
      HeightRule,
      PageOrientation,
      TableLayoutType,
      PageBreak,
    } = D;
    const F = 'Times New Roman',
      NAVY = '1F3864',
      LIGHT = 'EAF0F8',
      GROUP = 'D6E0F0',
      ACC = 'C00000';
    const C = AlignmentType.CENTER,
      LEFT = AlignmentType.LEFT;
    const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
    const noB = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
    const thin = { style: BorderStyle.SINGLE, size: 4, color: '8EA9DB' };
    const cb = { top: thin, bottom: thin, left: thin, right: thin };
    const bd = { style: BorderStyle.SINGLE, size: 12, color: NAVY };
    const t = (text, o = {}) =>
      new TextRun({
        text: String(text),
        font: o.font || F,
        size: o.size || 22,
        bold: o.bold,
        italics: o.italics,
        color: o.color,
      });
    const P = (runs, o = {}) =>
      new Paragraph({
        alignment: o.al || LEFT,
        spacing: { before: o.b || 0, after: o.a || 0 },
        children: Array.isArray(runs) ? runs : [runs],
      });
    const W_L = 15638,
      W_P = 10488;
    const SUB = norm(subj.name).toUpperCase(),
      TIME = norm(subj.time),
      HD = norm(ctx.hd || ctx.dh || ''), // thư ký hội đồng thi (BGH phân công; trống = người điều hành như bản cũ)
      HD_NOTE = HD && !norm(ctx.hd || '') ? ' (Điều hành – Giám sát)' : '',
      GB = norm(ctx.tk || ''); // thư ký buổi thi = người ghi biên bản
    const slot = subj.label ? ' – ' + subj.label : '';
    const dateTxt = `${ctx.buoi} – ${ctx.thu}, ${ctx.dateLong}${ctx.khoi ? ' – Khối ' + ctx.khoi : ''}${slot}`;
    const dateShort = `${ctx.buoi} – ${ctx.thu}, ${ctx.dateShort}${ctx.khoi ? ' – Khối ' + ctx.khoi : ''}${slot}`;

    function header(W, L1) {
      return new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [L1, W - L1],
        borders: noB,
        rows: [
          new TableRow({
            children: [
              new TableCell({
                width: { size: L1, type: WidthType.DXA },
                borders: noB,
                children: [
                  P(t('SỞ GIÁO DỤC VÀ ĐÀO TẠO TP. HỒ CHÍ MINH', { size: W < 12000 ? 19 : 21 }), { al: C }),
                  P(t(ctx.school.toUpperCase(), { size: 24, bold: true }), { al: C }),
                ],
              }),
              new TableCell({
                width: { size: W - L1, type: WidthType.DXA },
                borders: noB,
                children: [
                  P(t('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', { size: 24, bold: true }), { al: C }),
                  P(t('Độc lập – Tự do – Hạnh phúc', { size: 24, bold: true }), { al: C }),
                ],
              }),
            ],
          }),
        ],
      });
    }
    function titles(main) {
      return [
        P(t(main, { size: 30, bold: true, color: NAVY }), { al: C, b: 100 }),
        P(t('KIỂM TRA ' + ctx.ky.toUpperCase(), { size: 22, bold: true }), { al: C, a: 80 }),
      ];
    }
    function info(W, two) {
      const h = Math.floor(W / 2),
        sh = { type: ShadingType.CLEAR, fill: LIGHT, color: 'auto' };
      const ic = (runs, w) =>
        new TableCell({
          width: { size: w, type: WidthType.DXA },
          shading: sh,
          margins: { left: 140, top: 30, bottom: 30 },
          children: [P(runs)],
        });
      const k = s => t(s, { bold: true, color: NAVY });
      const rows = [
        new TableRow({
          children: [
            ic([k('Buổi: '), t(dateShort)], h),
            ic(
              [k('Môn kiểm tra: '), t(SUB, { bold: true, size: 28, color: ACC }), t(TIME ? `  (${TIME})` : '', { bold: true })],
              W - h,
            ),
          ],
        }),
      ];
      if (two)
        rows.push(
          new TableRow({
            children: [
              ic([k('Thư ký hội đồng thi: '), t(HD ? HD + HD_NOTE : '')], h),
              ic([k('Người ghi biên bản: '), t(GB || '.................................................................')], W - h),
            ],
          }),
        );
      return new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [h, W - h],
        borders: { top: bd, bottom: bd, left: bd, right: bd, insideHorizontal: none, insideVertical: none },
        rows,
      });
    }
    const spacer = (a = 80) => P(t('', { size: 6 }), { a });

    /* --- Bảng 1: luôn vừa đúng 1 trang ngang (để in và trình chiếu lên tivi) --- */
    const list = ordered(ctx.list);
    const HN = ctx.hnRooms || {};
    const HN_FILL = 'FFD966',
      HN_RED = 'C4122F';
    const GN = [
      'I. ĐIỀU HÀNH – TRỰC ĐỀ',
      `II. COI KIỂM TRA TẠI PHÒNG (P.${ctx.roomFrom || 1} – P.${ctx.rooms})`,
      'III. GIÁM SÁT HÀNH LANG – VĂN PHÒNG – KHÁC',
    ];
    const items = [];
    let lastG = -1;
    list.forEach((x, i) => {
      const g = groupOf(x.task);
      if (g !== lastG) {
        items.push({ group: GN[g] });
        lastG = g;
      }
      // Người gác thay: tên người gác ở dòng trên, dòng dưới ghi (thay …) bằng chữ nghiêng nhỏ
      const hn = /^P\.\d+$/.test(x.task) && HN[x.task.slice(2)];
      items.push([String(i + 1), x.orig ? `${x.name}\n(thay ${x.orig})` : x.name, x.to, x.task, hn ? hn.short : '', x.thuBai || '']);
    });
    const n = list.length;
    // Chiều cao tính theo "dòng": dòng thường = 1, dòng tiêu đề nhóm = 1, dòng có (thay …) = TW
    const TW = 1.85;
    const wOf = it => (it.group ? 1 : it[1].includes('\n') ? TW : 1);
    const groupAt = k => {
      for (let j = k; j >= 0; j--) if (items[j].group) return items[j].group;
      return '';
    };
    // Chia hai cột sao cho cột dài hơn ngắn nhất có thể (tính cả dòng tiêu đề nhóm và dòng "(tiếp)")
    let left = items.slice(),
      right = [],
      bestH = items.reduce((s, it) => s + wOf(it), 0);
    for (let k = 1; k < items.length; k++) {
      if (items[k - 1].group) continue; // không để tiêu đề nhóm nằm trơ cuối cột trái
      const L = items.slice(0, k),
        Rr = items.slice(k);
      if (!Rr[0].group) Rr.unshift({ group: groupAt(k - 1) + ' (tiếp)' });
      const h = Math.max(L.reduce((s, it) => s + wOf(it), 0), Rr.reduce((s, it) => s + wOf(it), 0));
      if (h < bestH - 1e-9) {
        bestH = h;
        left = L;
        right = Rr;
      }
    }
    const lines = Math.max(1, bestH);
    // Khổ ngang A4: cao 11906, lề trên 567, lề dưới 500. Phần đầu trang (quốc hiệu, tên bảng, khung thông tin) ≈ 2500,
    // chừa thêm 300 cho an toàn; hàng tiêu đề bảng cao HEADH.
    const HEADH = 470;
    const BUDGET = 11906 - 567 - 500 - 2500 - 300 - HEADH - 60;
    let rowH = Math.min(460, Math.floor(BUDGET / lines));
    let fs = Math.min(28, Math.floor((rowH - 40) / 11.5));
    if (fs < 11) {
      fs = 11;
      rowH = Math.max(rowH, 167);
    }
    const noteRowH = Math.round(rowH * TW);
    const HALF = 7700,
      GAP = 238;
    const cols = [500, 2400, 880, 1400, 1020, 520, 440, 540];
    const heads = ['STT', 'Họ và tên giáo viên', 'Tổ', 'Nhiệm vụ', 'Kiểm đếm\nbài', 'Vắng', 'Trễ', 'Ghi\nchú'];
    // Ước lượng bề rộng chữ (đơn vị em, phông Times New Roman) để thu nhỏ chữ trong ô khi chữ dài, tránh xuống dòng
    const emOf = (s, bold) => {
      let e = 0;
      for (const ch of String(s).normalize('NFD').replace(/[̀-ͯ]/g, '')) {
        if (ch === ' ') e += 0.25;
        else if ('…→—'.includes(ch)) e += 1;
        else if ('–'.includes(ch)) e += 0.5;
        else if (/[ijlrtf.,:;'()|!\-]/.test(ch)) e += 0.3;
        else if (/[mwMW]/.test(ch)) e += 0.9;
        else if (/[A-Z]/.test(ch)) e += 0.7;
        else e += 0.5;
      }
      return e * (bold ? 1.08 : 1);
    };
    const fitSz = (s, w, size, bold) => {
      const e = emOf(s, bold);
      return e > 0 ? Math.max(10, Math.min(size, Math.floor((w - 130) / (e * 10)))) : size;
    };
    // Cỡ chữ chung cho từng cột (tên, tổ, nhiệm vụ) để bảng đều đặn; chỉ chữ quá dài mới nhỏ hơn nữa
    const colSz = [1, 2, 3].reduce((o, i) => {
      const bold = i === 3;
      let m = fs;
      for (const it of items) if (!it.group) m = Math.min(m, fitSz(it[i].split('\n')[0], cols[i], fs, bold));
      o[i] = Math.max(m, Math.floor(fs * 0.85));
      return o;
    }, {});
    const cell = (txt, i, o = {}) =>
      new TableCell({
        width: { size: cols[i], type: WidthType.DXA },
        borders: cb,
        verticalAlign: VerticalAlign.CENTER,
        shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: 'auto' } : undefined,
        margins: { left: 60, right: 60, top: 15, bottom: 15 },
        children: String(txt)
          .split('\n')
          .map((s, j) => {
            const note = j > 0 && i === 1 && !o.head; // dòng "(thay …)" dưới tên
            const base = note ? Math.min(fs, colSz[1] || fs) - 3 : o.size || colSz[i] || fs;
            const size = o.wrap ? base : fitSz(s, cols[i], base, o.bold && !note);
            return P(t(s, { bold: o.bold, color: note ? '555555' : o.color, italics: note || undefined, size }), {
              al: i === 1 && !o.head ? LEFT : C,
            });
          }),
      });
    function half(arr) {
      const rows = [
        new TableRow({
          tableHeader: true,
          cantSplit: true,
          height: { value: HEADH, rule: HeightRule.EXACT },
          children: heads.map((h, i) =>
            cell(h, i, { head: true, bold: true, color: 'FFFFFF', fill: NAVY, size: i === 4 ? 14 : 18, wrap: i === 4 }),
          ),
        }),
      ];
      let z = 0;
      for (const r of arr) {
        if (r.group) {
          rows.push(
            new TableRow({
              cantSplit: true,
              height: { value: rowH, rule: HeightRule.EXACT },
              children: [
                new TableCell({
                  columnSpan: 8,
                  width: { size: HALF, type: WidthType.DXA },
                  borders: cb,
                  verticalAlign: VerticalAlign.CENTER,
                  shading: { type: ShadingType.CLEAR, fill: GROUP, color: 'auto' },
                  margins: { left: 100, top: 15, bottom: 15 },
                  children: [P(t(r.group, { bold: true, color: NAVY, size: fitSz(r.group, HALF, Math.min(fs, 22), true) }))],
                }),
              ],
            }),
          );
          z = 0;
          continue;
        }
        const fill = z++ % 2 ? 'F5F8FC' : undefined;
        rows.push(
          new TableRow({
            cantSplit: true,
            height: { value: r[1].includes('\n') ? noteRowH : rowH, rule: HeightRule.EXACT },
            children: [r[0], r[1], r[2], r[3], r[5] || '', '', '', r[4] || ''].map((v, i) =>
              cell(v, i, { fill: i === 3 && r[4] ? HN_FILL : fill, bold: i === 3 || i === 4 || i === 7, color: i === 3 || i === 4 ? NAVY : i === 7 ? HN_RED : undefined }),
            ),
          }),
        );
      }
      return new Table({ layout: TableLayoutType.FIXED, width: { size: HALF, type: WidthType.DXA }, columnWidths: cols, rows });
    }
    const outer = new Table({
      width: { size: W_L, type: WidthType.DXA },
      columnWidths: [HALF, GAP, HALF],
      borders: noB,
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: HALF, type: WidthType.DXA },
              borders: noB,
              margins: { left: 0, right: 0, top: 0, bottom: 0 },
              children: [half(left), P(t('', { size: 2 }))],
            }),
            new TableCell({ width: { size: GAP, type: WidthType.DXA }, borders: noB, children: [P(t(''))] }),
            new TableCell({
              width: { size: HALF, type: WidthType.DXA },
              borders: noB,
              margins: { left: 0, right: 0, top: 0, bottom: 0 },
              children: [half(right), P(t('', { size: 2 }))],
            }),
          ],
        }),
      ],
    });

    /* --- Sơ đồ chỗ ngồi --- */
    const DC = [2500, 1150, 2500, 1500, 2500, 1150, 2500];
    const dot = { style: BorderStyle.DOTTED, size: 4, color: 'BFBFBF' };
    const deskB = { style: BorderStyle.SINGLE, size: 12, color: NAVY };
    const dcell = (i, txt, o = {}) =>
      new TableCell({
        width: { size: DC[i], type: WidthType.DXA },
        columnSpan: o.span,
        verticalAlign: VerticalAlign.CENTER,
        borders: o.desk
          ? { top: deskB, bottom: deskB, left: deskB, right: deskB }
          : { top: dot, bottom: dot, left: dot, right: dot },
        shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: 'auto' } : undefined,
        children: [
          P(
            t(txt, {
              font: o.arrow ? 'Cambria Math' : F,
              size: o.size || (o.desk ? 34 : 30),
              bold: o.bold !== false,
              color: o.color || (o.desk ? NAVY : '404040'),
            }),
            { al: C },
          ),
        ],
      });
    const R = (h, cells) => new TableRow({ height: { value: h, rule: HeightRule.EXACT }, cantSplit: true, children: cells });
    const seats = Math.max(4, ctx.seats || 24),
      nr = Math.ceil(seats / 4);
    const rh = nr <= 6 ? [640, 420] : nr <= 8 ? [520, 300] : [440, 220];
    const dRows = [
      R(620, [
        dcell(0, ''),
        dcell(1, '⇩', { arrow: true, size: 48, color: '7F7F7F' }),
        dcell(2, 'BẢNG', { span: 3, fill: '404040', color: 'FFFFFF', size: 32 }),
        dcell(5, '⇩', { arrow: true, size: 48, color: '7F7F7F' }),
        dcell(6, ''),
      ]),
      R(
        300,
        DC.map((_, i) => dcell(i, '')),
      ),
    ];
    const mode = SEAT_MODES.includes(ctx.seatMode) ? ctx.seatMode : 'zz';
    const grid = seatGrid(seats, mode, { base: ctx.seatBase, step: ctx.seatStep });
    const byCol = mode === 'doc' || mode === 'doczz';
    const mixed = mode === 'tron';
    for (let k = 0; k < nr; k++) {
      const nums = grid[k];
      const lab = v => (v ? String(v) : '');
      const ar = byCol || mixed ? '' : mode === 'ngang' || k % 2 === 0 ? '→' : '←';
      // kiểu hàng ngang cùng chiều: không vẽ mũi tên giữa hai chỗ trống
      const arL = mode === 'ngang' && !(nums[0] && nums[1]) ? '' : ar,
        arR = mode === 'ngang' && !(nums[2] && nums[3]) ? '' : ar;
      dRows.push(
        R(rh[0], [
          dcell(0, lab(nums[0]), { desk: !!nums[0], fill: nums[0] ? LIGHT : undefined }),
          dcell(1, arL, { arrow: true }),
          dcell(2, lab(nums[1]), { desk: !!nums[1], fill: nums[1] ? LIGHT : undefined }),
          dcell(3, ''),
          dcell(4, lab(nums[2]), { desk: !!nums[2], fill: nums[2] ? LIGHT : undefined }),
          dcell(5, arR, { arrow: true }),
          dcell(6, lab(nums[3]), { desk: !!nums[3], fill: nums[3] ? LIGHT : undefined }),
        ]),
      );
      if (k < nr - 1) {
        // mũi tên giữa hai hàng bàn
        const down = i => {
          if (i % 2 || mixed) return '';
          const c = i / 2;
          if (byCol) {
            if (!nums[c] || !grid[k + 1][c]) return '';
            return mode === 'doczz' && c % 2 === 1 ? '↑' : '↓';
          }
          if (mode === 'ngang') return '';
          return (k % 2 === 0 && i === 6) || (k % 2 === 1 && i === 0) ? '↓' : '';
        };
        dRows.push(
          R(
            rh[1],
            DC.map((_, i) => dcell(i, down(i), { arrow: true })),
          ),
        );
      }
    }
    let diag = new Table({
      layout: TableLayoutType.FIXED,
      alignment: C,
      width: { size: DC.reduce((a, b) => a + b, 0), type: WidthType.DXA },
      columnWidths: DC,
      rows: dRows,
    });
    // Sơ đồ lấy từ file giáo viên điều hành tải lên
    const SF = ctx.seatFile && ctx.seatFile.rows && ctx.seatFile.rows.length ? ctx.seatFile : null;
    if (SF) {
      const TW = DC.reduce((a, b) => a + b, 0),
        cw = Math.floor(TW / SF.cols),
        widths = new Array(SF.cols).fill(cw);
      const fh = Math.max(300, Math.min(640, Math.floor(8200 / SF.rows.length)));
      const fs = SF.cols <= 8 ? (fh >= 500 ? 30 : 24) : SF.cols <= 12 ? 22 : 18;
      const fcell = c => {
        const board = /bảng|bục/i.test(c.t);
        const desk = !!c.t && !board;
        return new TableCell({
          width: { size: cw * c.span, type: WidthType.DXA },
          columnSpan: c.span > 1 ? c.span : undefined,
          verticalAlign: VerticalAlign.CENTER,
          borders: desk ? { top: deskB, bottom: deskB, left: deskB, right: deskB } : { top: dot, bottom: dot, left: dot, right: dot },
          shading: board ? { type: ShadingType.CLEAR, fill: '404040', color: 'auto' } : desk ? { type: ShadingType.CLEAR, fill: LIGHT, color: 'auto' } : undefined,
          children: [P(t(c.t, { size: board ? Math.max(fs, 24) : fs, bold: true, color: board ? 'FFFFFF' : NAVY }), { al: C })],
        });
      };
      diag = new Table({
        layout: TableLayoutType.FIXED,
        alignment: C,
        width: { size: cw * SF.cols, type: WidthType.DXA },
        columnWidths: widths,
        rows: SF.rows.map(r => new TableRow({ height: { value: fh, rule: HeightRule.ATLEAST }, cantSplit: true, children: r.map(fcell) })),
      });
    }
    const last = seats;

    /* --- Bảng 2, 3 --- */
    const roomList = list
      .filter(x => /^P\.\d+$/.test(x.task))
      .map(x => ({ p: +x.task.slice(2), gv: x.name }))
      .sort((a, b) => a.p - b.p);
    // Ghi chú dưới Bảng 2, 3: phòng có học sinh hòa nhập làm đề riêng (ô phòng tô màu)
    function hnNote() {
      const rows = roomList.filter(r => HN[r.p]);
      if (!rows.length) return [];
      return [
        P(
          [
            t('Lưu ý: ', { bold: true, color: HN_RED, size: 20 }),
            t('phòng tô màu có học sinh hòa nhập làm đề riêng – ', { italics: true, size: 20 }),
            t(rows.map(r => `P.${r.p}: ${HN[r.p].label}`).join('; ') + '.', { bold: true, color: HN_RED, size: 20 }),
          ],
          { b: 60, a: 0 },
        ),
      ];
    }
    function bigTable(kind, W) {
      let cols, heads, body;
      if (kind === 2) {
        cols = [600, 3000, 1100, 1300, 1300, 1100, 2088];
        heads = [
          [
            ['STT', 1, 2],
            ['Họ và tên giáo viên', 1, 2],
            ['Coi phòng', 1, 2],
            ['Số đề in trên túi đề', 2, 1],
            ['Túi hồ sơ', 1, 2],
            ['Chữ ký giáo viên', 1, 2],
          ],
          [['Tự luận'], ['Trắc nghiệm']],
        ];
        body = roomList.map((r, i) => [String(i + 1), r.gv, 'P.' + r.p, '', '', String(r.p), '']);
      } else {
        cols = [550, 800, 800, 1000, 2600, 1100, 1100, 850, 850, 3000, 2988];
        heads = [
          [
            ['STT', 1, 3],
            ['Phòng', 1, 3],
            ['Sĩ số', 1, 3],
            ['Hiện diện', 1, 3],
            ['SBD học sinh vắng', 1, 3],
            ['Tình hình nộp bài kiểm tra', 4, 1],
            ['Họ và tên giáo viên', 1, 3],
            ['Chữ ký giáo viên', 1, 3],
          ],
          [
            ['Số bài thất lạc', 1, 2],
            ['Số bài nộp', 1, 2],
            ['Số tờ', 2, 1],
          ],
          [['TL'], ['TN']],
        ];
        // Học sinh vắng của môn này: { phòng: [SBD, …] }; có sĩ số thì tính luôn số hiện diện
        const vang = (ctx.vang && ctx.vang[subjectId(subj)]) || {};
        body = roomList.map((r, i) => {
          const ds = (vang[r.p] || []).map(norm).filter(Boolean);
          const ss = ctx.siSo[r.p] || '';
          const hd = ds.length && /^\d+$/.test(ss) && +ss >= ds.length ? String(+ss - ds.length) : '';
          return [String(i + 1), String(r.p), ss, hd, ds.join(', '), '', '', '', '', r.gv, ''];
        });
      }
      const grid = heads.map(() => Array(cols.length).fill(false));
      const hRows = heads.map((row, ri) => {
        const cells = [];
        let ci = 0;
        for (const [txt, cs = 1, rs = 1] of row) {
          while (grid[ri][ci]) ci++;
          for (let a = 0; a < rs; a++) for (let b = 0; b < cs; b++) grid[ri + a][ci + b] = true;
          const w = cols.slice(ci, ci + cs).reduce((x, y) => x + y, 0);
          cells.push(
            new TableCell({
              width: { size: w, type: WidthType.DXA },
              columnSpan: cs > 1 ? cs : undefined,
              rowSpan: rs > 1 ? rs : undefined,
              borders: cb,
              verticalAlign: VerticalAlign.CENTER,
              shading: { type: ShadingType.CLEAR, fill: NAVY, color: 'auto' },
              margins: { left: 40, right: 40 },
              children: [P(t(txt, { bold: true, color: 'FFFFFF', size: 20 }), { al: C })],
            }),
          );
          ci += cs;
        }
        return new TableRow({ tableHeader: true, height: { value: 300, rule: HeightRule.ATLEAST }, children: cells });
      });
      const RH = kind === 3 ? 330 : roomList.length > 31 ? 300 : 345;
      const nameCol = kind === 2 ? 1 : 9,
        roomCol = kind === 2 ? 2 : 1;
      const bRows = body.map(
        (r, i) =>
          new TableRow({
            cantSplit: true,
            // dòng có SBD vắng được phép cao thêm nếu nhiều số (dòng khác giữ nguyên)
            height: { value: RH, rule: kind === 3 && r[4] ? HeightRule.ATLEAST : HeightRule.EXACT },
            children: r.map(
              (v, j) =>
                new TableCell({
                  width: { size: cols[j], type: WidthType.DXA },
                  borders: cb,
                  verticalAlign: VerticalAlign.CENTER,
                  shading: j === roomCol && HN[roomList[i].p]
                    ? { type: ShadingType.CLEAR, fill: HN_FILL, color: 'auto' }
                    : i % 2 ? { type: ShadingType.CLEAR, fill: 'F5F8FC', color: 'auto' } : undefined,
                  margins: { left: 80, right: 60 },
                  children: [
                    P(t(v, { size: kind === 3 && j === 4 && v.length > 22 ? 18 : 22, bold: j === roomCol, color: j === roomCol ? NAVY : undefined }), {
                      al: j === nameCol ? LEFT : C,
                    }),
                  ],
                }),
            ),
          }),
      );
      return new Table({
        layout: TableLayoutType.FIXED,
        width: { size: W, type: WidthType.DXA },
        columnWidths: cols,
        rows: [...hRows, ...bRows],
      });
    }
    function sign(W) {
      const h = Math.floor(W / 2);
      return new Table({
        width: { size: W, type: WidthType.DXA },
        columnWidths: [h, W - h],
        borders: noB,
        rows: [
          new TableRow({
            cantSplit: true,
            children: [
              new TableCell({
                width: { size: h, type: WidthType.DXA },
                borders: noB,
                children: [
                  P(t('THƯ KÝ HỘI ĐỒNG THI', { bold: true, size: 23 }), { al: C, b: 140 }),
                  P(t('(Ký và ghi rõ họ tên)', { italics: true, size: 20 }), { al: C, a: 700 }),
                  P(t(HD, { bold: true, size: 23 }), { al: C }),
                ],
              }),
              new TableCell({
                width: { size: W - h, type: WidthType.DXA },
                borders: noB,
                children: [
                  P(t('NGƯỜI GHI BIÊN BẢN', { bold: true, size: 23 }), { al: C, b: 140 }),
                  P(t('(Ký và ghi rõ họ tên)', { italics: true, size: 20 }), { al: C, a: 700 }),
                  GB ? P(t(GB, { bold: true, size: 23 }), { al: C }) : P(t('')),
                ],
              }),
            ],
          }),
        ],
      });
    }

    const LAND = {
      size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE },
      margin: { top: 567, bottom: 500, left: 600, right: 600 },
    };
    const PORT = { size: { width: 11906, height: 16838 }, margin: { top: 567, bottom: 500, left: 709, right: 709 } };
    let sections = [
      {
        properties: { page: LAND },
        children: [
          header(W_L, 6000),
          ...titles('BẢNG PHÂN CÔNG VÀ TÌNH HÌNH GIÁO VIÊN COI KIỂM TRA'),
          info(W_L, true),
          spacer(),
          outer,
          // Sang trang bằng "ngắt trang trước đoạn" để Bảng 1 dài vừa 1 trang không sinh thêm trang trắng
          new Paragraph({
            pageBreakBefore: true,
            alignment: C,
            spacing: { before: 200, after: 0 },
            children: [t('SƠ ĐỒ ĐÁNH SỐ BÁO DANH – CHỖ NGỒI THÍ SINH', { size: 34, bold: true, color: '00A651' })],
          }),
          P(
            t(
              `Môn ${SUB}${TIME ? ' (' + TIME + ')' : ''}${ctx.khoi ? ' – Khối ' + ctx.khoi : ''} – Kiểm tra ${ctx.ky.charAt(0).toLowerCase() + ctx.ky.slice(1)}`,
              { size: 24, italics: true },
            ),
            { al: C, a: 300 },
          ),
          diag,
          P(
            [
              t('Cách đánh số: ', { bold: true, color: NAVY, size: 24 }),
              t(SF ? 'sơ đồ theo file của giáo viên điều hành tải lên.' : seatText(last, mode), { size: 24 }),
            ],
            { al: C, b: 300 },
          ),
        ],
      },
      {
        properties: { page: PORT },
        children: [
          header(W_P, 4900),
          ...titles('BIÊN BẢN NHẬN TÚI ĐỀ KIỂM TRA VÀ HỒ SƠ PHÒNG THI'),
          info(W_P, false),
          spacer(100),
          bigTable(2, W_P),
          ...hnNote(),
          sign(W_P),
        ],
      },
      {
        properties: { page: LAND },
        children: [
          header(W_L, 6000),
          ...titles('BIÊN BẢN THU BÀI KIỂM TRA TẠI PHÒNG HỘI ĐỒNG'),
          info(W_L, false),
          spacer(100),
          bigTable(3, W_L),
          ...hnNote(),
          sign(W_L),
        ],
      },
    ];

    const hs = ctx.hshn || [];
    if (hs.length) {
      const k = subjKey(subj.name);
      const groupedNames = subj.ca ? subj.name.split('/').map(subjKey) : [];
      const hc = [700, 3400, 1100, 2900, 1200, 1188];
      const hh = ['STT', 'Họ và tên học sinh', 'Lớp', subj.ca ? 'Giáo viên dạy các môn trong ca' : 'GV dạy môn ' + norm(subj.name), 'Phòng thi', 'Ghi chú'];
      const hRow = new TableRow({
        tableHeader: true,
        height: { value: 420, rule: HeightRule.ATLEAST },
        children: hh.map(
          (h, i) =>
            new TableCell({
              width: { size: hc[i], type: WidthType.DXA },
              borders: cb,
              verticalAlign: VerticalAlign.CENTER,
              shading: { type: ShadingType.CLEAR, fill: NAVY, color: 'auto' },
              children: [P(t(h, { bold: true, color: 'FFFFFF', size: 21 }), { al: C })],
            }),
        ),
      });
      const bR = hs.map(
        (x, i) =>
          new TableRow({
            cantSplit: true,
            height: { value: 400, rule: HeightRule.ATLEAST },
            children: [String(i + 1), x.name, x.lop, (subj.ca ? [...new Set(groupedNames.map(key => x.gv[key]).filter(Boolean))].join(', ') : x.gv[k] || (Object.keys(x.gv).length ? '—' : '')) || '', '', ''].map(
              (v, j) =>
                new TableCell({
                  width: { size: hc[j], type: WidthType.DXA },
                  borders: cb,
                  verticalAlign: VerticalAlign.CENTER,
                  shading: i % 2 ? { type: ShadingType.CLEAR, fill: 'F5F8FC', color: 'auto' } : undefined,
                  margins: { left: 90, right: 60 },
                  children: [P(t(v, { size: 23, bold: j === 1 }), { al: j === 1 || j === 3 ? LEFT : C })],
                }),
            ),
          }),
      );
      sections.push({
        properties: { page: PORT },
        children: [
          header(W_P, 4900),
          ...titles('DANH SÁCH HỌC SINH HÒA NHẬP' + (ctx.khoi ? ' – KHỐI ' + ctx.khoi : '')),
          info(W_P, false),
          spacer(100),
          new Table({
            layout: TableLayoutType.FIXED,
            width: { size: W_P, type: WidthType.DXA },
            columnWidths: hc,
            rows: [hRow, ...bR],
          }),
          P([t('Tổng cộng: ', { bold: true, color: NAVY, size: 23 }), t(hs.length + ' học sinh hòa nhập.', { size: 23 })], {
            b: 160,
          }),
          sign(W_P),
        ],
      });
    }
    return new Document({
      creator: ctx.school,
      title: 'Biên bản coi kiểm tra – ' + SUB,
      styles: { default: { document: { run: { font: F, size: 22 } } } },
      sections,
    });
  }

  /** Bỏ dấu tiếng Việt và ký tự lạ để tên file an toàn trên mọi máy. */
  const safeName = s =>
    String(s)
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .replace(/[^A-Za-z0-9 ._-]/g, '')
      .replace(/\s+/g, '_');

  /* ---------- File sơ đồ chỗ ngồi do giáo viên điều hành tải lên (Excel hoặc Word) ----------
     Kết quả: { rows: [[{ t, span }]], cols } – mỗi ô một chỗ/nhãn, ô trống là lối đi. */
  const SEAT_MAX_COLS = 16,
    SEAT_MAX_ROWS = 30;
  function tidyGrid(raw) {
    // raw: mảng hàng, mỗi hàng mảng { t, span }
    let rows = raw.map(r => r.map(c => ({ t: norm(String(c.t == null ? '' : c.t)), span: Math.max(1, c.span || 1) })));
    const width = r => r.reduce((a, c) => a + c.span, 0);
    const empty = r => r.every(c => !c.t);
    while (rows.length && empty(rows[0])) rows.shift();
    while (rows.length && empty(rows[rows.length - 1])) rows.pop();
    if (!rows.length) return null;
    const cols = Math.max(...rows.map(width));
    // cột trống ở hai bên (tính theo vị trí lưới)
    const filled = new Array(cols).fill(false);
    rows.forEach(r => {
      let x = 0;
      r.forEach(c => {
        if (c.t) for (let i = 0; i < c.span; i++) filled[x + i] = true;
        x += c.span;
      });
    });
    const first = filled.indexOf(true),
      last = filled.lastIndexOf(true);
    rows = rows.map(r => {
      const out = [];
      let x = 0;
      r.forEach(c => {
        const a = Math.max(x, first),
          b = Math.min(x + c.span - 1, last);
        if (b >= a) out.push({ t: c.t, span: b - a + 1 });
        x += c.span;
      });
      const w = out.reduce((s, c) => s + c.span, 0);
      for (let i = w; i < last - first + 1; i++) out.push({ t: '', span: 1 });
      return out;
    });
    return { rows, cols: last - first + 1 };
  }
  function seatGridFromSheet(ws) {
    if (!ws || !ws['!ref']) return null;
    const rg = XLSX.utils.decode_range(ws['!ref']);
    const covered = {},
      spanAt = {};
    (ws['!merges'] || []).forEach(m => {
      spanAt[m.s.r + ',' + m.s.c] = m.e.c - m.s.c + 1;
      for (let r = m.s.r; r <= m.e.r; r++)
        for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) covered[r + ',' + c] = m.s.r === r ? 'h' : 'v';
    });
    const raw = [];
    for (let r = rg.s.r; r <= rg.e.r; r++) {
      const row = [];
      for (let c = rg.s.c; c <= rg.e.c; c++) {
        const k = r + ',' + c;
        if (covered[k] === 'h') continue;
        if (covered[k] === 'v') {
          row.push({ t: '', span: 1 });
          continue;
        }
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        row.push({ t: cell ? (cell.w != null ? cell.w : cell.v) : '', span: spanAt[k] || 1 });
      }
      raw.push(row);
    }
    return raw;
  }
  function seatGridFromDocXml(xml) {
    // lấy bảng đầu tiên (không lấy bảng lồng bên trong)
    const re = /<(\/?)w:(tbl|tr|tc|t|p|gridSpan)\b([^>]*?)(\/?)>/g;
    let m,
      depth = 0,
      raw = null,
      row = null,
      cell = null,
      inT = false,
      tStart = 0,
      done = false;
    while (!done && (m = re.exec(xml))) {
      const [, close, tag, attrs, selfClose] = m;
      if (tag === 'tbl') {
        if (!close) {
          depth++;
          if (depth === 1 && !raw) raw = [];
        } else {
          depth--;
          if (depth === 0 && raw) done = true;
        }
        continue;
      }
      if (depth !== 1) continue;
      if (tag === 'tr') {
        if (!close) row = [];
        else if (row) {
          raw.push(row);
          row = null;
        }
      } else if (tag === 'tc') {
        if (!close) cell = { parts: [], span: 1 };
        else if (cell && row) {
          row.push({ t: cell.parts.join(' ').trim(), span: cell.span });
          cell = null;
        }
      } else if (tag === 'gridSpan' && cell && !close) {
        const v = /w:val="(\d+)"/.exec(attrs);
        if (v) cell.span = +v[1];
      } else if (tag === 'p' && close && cell) {
        cell.parts.push('');
      } else if (tag === 't' && cell && !selfClose) {
        if (!close) {
          inT = true;
          tStart = re.lastIndex;
        } else if (inT) {
          const txt = xml
            .slice(tStart, m.index)
            .replace(/&lt;/g, '<')
            .replace(/&gt;/g, '>')
            .replace(/&quot;/g, '"')
            .replace(/&apos;/g, "'")
            .replace(/&amp;/g, '&');
          if (!cell.parts.length) cell.parts.push('');
          cell.parts[cell.parts.length - 1] += txt;
          inT = false;
        }
      }
    }
    return raw;
  }
  async function parseSeatFile(fileName, bytes) {
    const ext = (/\.([a-z0-9]+)$/i.exec(fileName || '') || [])[1];
    const e = (ext || '').toLowerCase();
    let raw = null;
    if (e === 'doc') throw new UserError('File Word dạng cũ (.doc) chưa đọc được.', 'Thầy cô mở file bằng Word, chọn Lưu thành (Save As) kiểu .docx rồi tải lại.');
    if (e === 'docx') {
      let zip;
      try {
        zip = await JSZip.loadAsync(bytes);
      } catch (err) {
        throw new UserError('Không mở được file Word này.', 'File có thể bị hỏng hoặc không phải file .docx.');
      }
      const f = zip.file('word/document.xml');
      if (!f) throw new UserError('Không mở được file Word này.', 'File có thể bị hỏng hoặc không phải file .docx.');
      raw = seatGridFromDocXml(await f.async('string'));
      if (!raw) throw new UserError('File Word không có bảng nào.', 'Sơ đồ cần vẽ bằng một bảng (Insert → Table), mỗi ô là một chỗ ngồi. Ô để trống là lối đi.');
    } else if (e === 'xlsx' || e === 'xls' || e === 'xlsm') {
      let wb;
      try {
        wb = XLSX.read(bytes, { type: 'array' });
      } catch (err) {
        throw new UserError('Không mở được file Excel này.', 'File có thể bị hỏng hoặc có mật khẩu.');
      }
      raw = seatGridFromSheet(wb.Sheets[wb.SheetNames[0]]);
    } else throw new UserError('Chỉ nhận file Excel (.xlsx, .xls) hoặc Word (.docx).', 'Thầy cô chọn lại file sơ đồ.');
    const g = raw && tidyGrid(raw);
    const n = g ? g.rows.reduce((a, r) => a + r.filter(c => c.t).length, 0) : 0;
    if (!g || n < 2)
      throw new UserError(
        'File sơ đồ trống hoặc chỉ có một ô chữ.',
        e === 'docx' ? 'Bảng đầu tiên trong file cần có các ô ghi số báo danh (hoặc chữ BẢNG).' : 'Trang tính đầu tiên cần có các ô ghi số báo danh (hoặc chữ BẢNG).',
      );
    if (g.cols > SEAT_MAX_COLS || g.rows.length > SEAT_MAX_ROWS)
      throw new UserError(
        `Sơ đồ quá lớn (${g.rows.length} hàng × ${g.cols} cột).`,
        `Một trang biên bản chứa được tối đa ${SEAT_MAX_ROWS} hàng × ${SEAT_MAX_COLS} cột. Thầy cô xóa bớt hàng, cột thừa trong file.`,
      );
    return g;
  }

  /* Sơ đồ chỗ ngồi: 4 dãy bàn, trả về các hàng (từ bàn đầu), mỗi hàng 4 số (0 = chỗ trống) */
  const SEAT_MODES = ['zz', 'ngang', 'doc', 'doczz', 'tron'];
  /* Sơ đồ "tách chỗ" cho môn sau: hai em đã ngồi gần nhau ở môn trước (cạnh, trước – sau, chéo, kể cả cách lối đi)
     thì ở môn này không ngồi gần nhau, và không em nào ngồi lại đúng chỗ cũ. Kết quả cố định theo số chỗ, kiểu môn 1 và thứ tự môn. */
  const mixCache = {};
  function mixGrid(seats, base, step) {
    const key = seats + '|' + base + '|' + step;
    if (mixCache[key]) return mixCache[key];
    let prev = plainGrid(seats, SEAT_MODES.includes(base) && base !== 'tron' ? base : 'zz');
    for (let k = 1; k <= step; k++) prev = nextMix(prev, seats, k, true) || nextMix(prev, seats, k, false) || fallbackMix(prev, seats);
    return (mixCache[key] = prev);
  }
  function nextMix(prevGrid, seats, k, strict) {
    const cells = [],
      pos = {};
    prevGrid.forEach((row, r) => row.forEach((v, c) => {
      if (v) {
        cells.push({ r, c });
        pos[v] = { r, c };
      }
    }));
    // strict: cách lối đi giữa (cột 2 – cột 3) vẫn tính là gần; không strict: lối đi tách hai bên
    const side = c => (c < 2 ? 0 : 1);
    const near = (a, b) => Math.abs(a.r - b.r) <= 1 && Math.abs(a.c - b.c) <= 1 && (strict || side(a.c) === side(b.c));
    const bad = Array.from({ length: seats + 1 }, () => new Set());
    for (let a = 1; a <= seats; a++) for (let b = a + 1; b <= seats; b++) if (pos[a] && pos[b] && near(pos[a], pos[b])) bad[a].add(b), bad[b].add(a);
    let seed = k * 7919 + seats * 31 + (strict ? 1 : 2);
    const rnd = () => (seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648;
    const order = cells.map(c => ({ c, k: rnd() })).sort((x, y) => x.k - y.k).map(x => x.c);
    const at = new Map(),
      used = new Set();
    let steps = 0;
    const ok = (s, cell) => {
      if (pos[s].r === cell.r && pos[s].c === cell.c) return false;
      for (const [t, pc] of at) if (bad[s].has(t) && near(cell, pc)) return false;
      return true;
    };
    const dfs = s => {
      if (s > seats) return true;
      if (++steps > 250000) return false;
      for (const cell of order) {
        const id = cell.r * 4 + cell.c;
        if (used.has(id) || !ok(s, cell)) continue;
        used.add(id);
        at.set(s, cell);
        if (dfs(s + 1)) return true;
        used.delete(id);
        at.delete(s);
      }
      return false;
    };
    if (!dfs(1)) return null;
    const g = prevGrid.map(row => row.map(() => 0));
    for (const [s, cell] of at) g[cell.r][cell.c] = s;
    return g;
  }
  // phòng quá ít chỗ, không tách được: đổi chiều hàng ngang ↔ dãy dọc
  function fallbackMix(prevGrid, seats) {
    const g = plainGrid(seats, 'doc');
    return JSON.stringify(g) === JSON.stringify(prevGrid) ? plainGrid(seats, 'zz') : g;
  }
  function seatGrid(seatsIn, mode, opt = {}) {
    if (mode === 'tron') return mixGrid(Math.max(4, seatsIn || 24), opt.base || 'zz', Math.max(1, opt.step || 1));
    return plainGrid(seatsIn, mode);
  }
  function plainGrid(seatsIn, mode) {
    const seats = Math.max(4, seatsIn || 24),
      nr = Math.ceil(seats / 4);
    const g = [];
    for (let r = 0; r < nr; r++) {
      const row = [];
      for (let c = 0; c < 4; c++) {
        let v;
        if (mode === 'ngang') v = r * 4 + c + 1;
        else if (mode === 'doc') v = c * nr + r + 1;
        else if (mode === 'doczz') v = c * nr + (c % 2 === 0 ? r : nr - 1 - r) + 1;
        else v = r * 4 + (r % 2 === 0 ? c : 3 - c) + 1;
        row.push(v <= seats ? v : 0);
      }
      g.push(row);
    }
    return g;
  }
  function seatText(seatsIn, mode) {
    const seats = Math.max(4, seatsIn || 24),
      nr = Math.ceil(seats / 4);
    if (mode === 'tron')
      return 'sơ đồ tách chỗ – các em đã ngồi gần nhau ở môn trước (cạnh nhau, trước – sau, chéo) được xếp xa nhau ở môn này; giám thị cho học sinh ngồi đúng số báo danh in trên sơ đồ.';
    if (mode === 'ngang')
      return `số báo danh chạy theo hàng ngang, hàng nào cũng từ trái sang phải – hàng 1 (1 → 4), hàng 2 (5 → 8), cứ thế đến số ${seats}.`;
    if (mode === 'doc')
      return `số báo danh chạy theo từng dãy bàn dọc, dãy nào cũng từ trên xuống – dãy 1 bên trái (1 → ${nr}), dãy 2 (${nr + 1} → ${Math.min(2 * nr, seats)}), cứ thế đến số ${seats}.`;
    if (mode === 'doczz')
      return `số báo danh chạy theo dãy bàn dọc hình zíc-zắc – dãy 1 bên trái từ trên xuống (1 → ${nr}), dãy 2 quay ngược từ dưới lên (${nr + 1} → ${Math.min(2 * nr, seats)}), cứ thế đến số ${seats}.`;
    return `số báo danh chạy theo hình zíc-zắc – hàng 1 từ trái sang phải (1 → 4), hàng 2 quay ngược từ phải sang trái (5 → 8), cứ thế đến số ${seats}.`;
  }

  function fileName(ctx, subj) {
    return safeName(`Bien ban coi KT ${subj.label ? subj.label + ' ' : ''}${norm(subj.name)} ${ctx.buoi} ${ctx.dateShort.replace(/\//g, '-')}`) + '.docx';
  }
  function handoverName(ctx) {
    return safeName(`Bang dieu dong giam thi K12 ${ctx.dateShort.replace(/\//g, '-')}`) + '.docx';
  }
  function zipName(ctx) {
    return safeName(`Bien ban coi KT ${ctx.buoi} ${ctx.dateShort.replace(/\//g, '-')}`) + '.zip';
  }

  /* ---------- Sĩ số các phòng ---------- */
  const ROOM_RE = 'p(?:h[oòóỏõọ]ng)?\\s*\\.?\\s*(?:thi\\s*)?(?:s[oốồổỗộ]\\s*)?';
  /**
   * Đọc ô "Sĩ số các phòng". Hiểu được:
   *  - một số cho mọi phòng: "24";
   *  - lần lượt từ P.1: "24 24 23 …" (cách nhau bằng dấu cách, dấu phẩy hoặc xuống dòng);
   *  - ghi kèm phòng: "P.1: 24", "Phòng 2 = 25", "P.3 22", cả khoảng "P.1 – P.10: 24".
   * Trả về { phòng: 'sĩ số' }.
   */
  function parseSiSo(text, nRooms) {
    const s = String(text == null ? '' : text).normalize('NFC');
    const out = {};
    const one = new RegExp('^' + ROOM_RE + '(\\d+)(?:\\s*(?:-|–|—|đến|tới)\\s*(?:' + ROOM_RE + ')?(\\d+))?\\s*[:=]?\\s*(\\d+)\\s*(?:hs|học sinh|em)?\\.?$', 'i');
    const parts = s.split(/[\n;,]+/).map(x => x.trim()).filter(Boolean);
    let labeled = false;
    parts.forEach(x => {
      const m = x.match(one);
      if (!m) return;
      labeled = true;
      const a = +m[1],
        b = m[2] ? +m[2] : a;
      for (let i = Math.min(a, b); i <= Math.max(a, b) && i <= 200; i++) if (i > 0) out[i] = String(+m[3]);
    });
    if (labeled) return out;
    const raw = s.match(/\d+/g) || [];
    if (raw.length === 1) for (let i = 1; i <= (nRooms || 0); i++) out[i] = raw[0];
    else raw.forEach((v, i) => (out[i + 1] = v));
    return out;
  }

  /**
   * Đọc file danh sách thí sinh (Excel) để đếm sĩ số từng phòng.
   * Cách 1: một trang tính có cột "Phòng thi" (mỗi dòng một học sinh).
   * Cách 2: mỗi phòng một trang tính (tên trang có số phòng), có cột SBD hoặc Họ tên.
   * Trả về { rooms: [{ p, label, n }], total, how }.
   */
  function parseRoster(arrayBuffer) {
    const wb = readWorkbook(arrayBuffer);
    const isRoom = x => /^(phòng|p\.?\s*thi|phòng thi|số phòng|phòng kiểm tra|phòng kt)$/.test(x) || /^phòng (thi|kiểm tra|kt)\b/.test(x);
    const isId = x => /^(sbd|số báo danh|số bd|họ và tên|họ tên|họ và tên học sinh|họ tên học sinh|họ và tên thí sinh|họ tên thí sinh|mã học sinh|mã hs)$/.test(x);
    const findHead = rows => {
      for (let r = 0; r < Math.min(rows.length, 30); r++) {
        let roomC = -1,
          idC = -1;
        (rows[r] || []).forEach((v, c) => {
          const x = low(v).replace(/\s*\(.*\)$/, '');
          if (!x || x.length > 40) return;
          if (roomC < 0 && isRoom(x)) roomC = c;
          if (idC < 0 && isId(x)) idC = c;
        });
        if (idC >= 0 || roomC >= 0) return { r, roomC, idC };
      }
      return null;
    };
    const roomNo = v => {
      const m = norm(v).match(/\d+/);
      return m ? +m[0] : null;
    };
    const finish = (list, how) => {
      // Đổi nhãn phòng thành P.1, P.2…: dùng số trong nhãn; nếu nhãn không có số hoặc trùng số thì đánh theo thứ tự
      const nums = list.map(x => roomNo(x.label));
      const ok = nums.every(n => n && n > 0 && n <= 200) && new Set(nums).size === nums.length;
      const rooms = list.map((x, i) => ({ p: ok ? nums[i] : i + 1, label: x.label, n: x.n }));
      rooms.sort((a, b) => a.p - b.p);
      return { rooms, total: rooms.reduce((t, x) => t + x.n, 0), how, byOrder: !ok };
    };
    // Cách 1: cột Phòng thi
    for (const sn of wb.SheetNames) {
      const rows = sheetRows(wb, sn);
      const h = findHead(rows);
      if (!h || h.roomC < 0) continue;
      const map = new Map();
      for (let r = h.r + 1; r < rows.length; r++) {
        const row = rows[r] || [];
        const room = norm(row[h.roomC]);
        if (!room || isRoom(low(room))) continue;
        if (h.idC >= 0 && !norm(row[h.idC])) continue;
        if (h.idC >= 0 && isId(low(row[h.idC]))) continue;
        map.set(room, (map.get(room) || 0) + 1);
      }
      if (map.size) return finish([...map].map(([label, n]) => ({ label, n })), 'column');
    }
    // Cách 2: mỗi phòng một trang tính
    const list = [];
    for (const sn of wb.SheetNames) {
      if (roomNo(sn) == null) continue;
      const rows = sheetRows(wb, sn);
      const h = findHead(rows);
      if (!h || h.idC < 0) continue;
      let n = 0;
      for (let r = h.r + 1; r < rows.length; r++) {
        const v = norm((rows[r] || [])[h.idC]);
        if (v && !isId(low(v)) && !/^(tổng|cộng|danh sách)/i.test(v)) n++;
      }
      if (n) list.push({ label: sn, n });
    }
    if (list.length) return finish(list, 'sheets');
    throw new UserError(
      'Không thấy cột "Phòng thi" trong file danh sách thí sinh.',
      'File cần có hàng tiêu đề với cột "Phòng thi" (hoặc "Phòng") và cột "SBD" hoặc "Họ và tên", mỗi dòng một học sinh. Hoặc mỗi phòng một trang tính, tên trang có số phòng (ví dụ P01). Thầy cô xem file mẫu.',
    );
  }

  return {
    parse,
    parseHSHN,
    parseSiSo,
    parseRoster,
    autoAssign,
    validate,
    rotateRooms,
    hvStep,
    ordered,
    groupOf,
    buildDoc,
    buildHandover,
    handoverName,
    fileName,
    zipName,
    seatGrid,
    seatText,
    parseSeatFile,
    SEAT_MODES,
    subjKey,
    subjectId,
    fmtShort,
    fmtLong,
    norm,
    DAYS,
    UserError,
  };
})();
if (typeof module !== 'undefined') module.exports = BB;
