/* Website theo dõi tồn kho – 2 tab: Đối chiếu hạn mức · Chưa mua
 * Đọc trực tiếp file "Tồn kho.xlsx": chỉ cần sửa và lưu Excel, website tự cập nhật
 * (khi mở trang và mỗi phút một lần).
 */
'use strict';

/* ===== Thiết lập (có thể sửa) ===== */
const CAU_HINH = {
  nguon: '../Tồn kho.xlsx',            // đường dẫn tới file Excel, tính từ index.html
  tuCapNhatGiay: 30,                    // bao lâu kiểm tra dữ liệu mới một lần
};

/* ---------------- Tiện ích ---------------- */
const norm = s => String(s ?? '').normalize('NFC').trim().toLowerCase();
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function num(v) {
  if (typeof v === 'number' && isFinite(v)) return v;
  if (typeof v === 'string') { const t = v.replace(/,/g, '').trim(); if (t !== '' && !isNaN(+t)) return +t; }
  return null;
}
function fmtDate(ms) {
  if (ms == null) return '–';
  const d = new Date(ms);
  return `${String(d.getUTCMonth() + 1).padStart(2, '0')}/${String(d.getUTCDate()).padStart(2, '0')}/${d.getUTCFullYear()}`;
}

/* ---------------- Đọc file Excel ---------------- */
function readWorkbook(buf) {
  const wb = XLSX.read(buf, { type: 'array', cellFormula: true, cellDates: false, sheetStubs: true });
  const sheet = name => { const k = wb.SheetNames.find(n => norm(n) === norm(name)); return k ? wb.Sheets[k] : null; };
  const get = (ws, r, c, depth = 0) => {             // giá trị ô; công thức =Sheet!A1 chưa có kết quả thì tự dò
    if (!ws) return null;
    const cell = ws[XLSX.utils.encode_cell({ r, c })];
    if (!cell || cell.t === 'e') return null;
    if (cell.v !== undefined && cell.t !== 'z') return cell.v;
    if (cell.f && depth < 8) {
      const m = cell.f.match(/^'?([^'!]+)'?!\$?([A-Z]{1,3})\$?(\d+)$/);
      if (m) { const ref = XLSX.utils.decode_cell(m[2] + m[3]); return get(sheet(m[1]), ref.r, ref.c, depth + 1); }
    }
    return null;
  };
  return { sheet, get };
}
function headerRow(book, ws, R) {
  for (let r = R.s.r; r <= Math.min(R.e.r, R.s.r + 6); r++)
    for (let c = R.s.c; c <= Math.min(R.e.c, 30); c++)
      if (norm(book.get(ws, r, c)) === 'tên hàng') return r;
  return -1;
}
function buildModel(buf) {                           // các dòng đã mua trong sheet Nhập
  const book = readWorkbook(buf), ws = book.sheet('Nhập');
  if (!ws || !ws['!ref']) throw new Error('Không tìm thấy sheet "Nhập" trong file Excel.');
  const R = XLSX.utils.decode_range(ws['!ref']), hr = headerRow(book, ws, R);
  if (hr < 0) throw new Error('Sheet "Nhập" không có cột "Tên hàng".');
  const col = {};
  for (let c = R.s.c; c <= R.e.c; c++) col[norm(book.get(ws, hr, c))] = c;
  if (col['số lượng'] == null) throw new Error('Sheet "Nhập" không có cột "Số lượng".');
  const at = (r, h) => (col[h] == null ? null : book.get(ws, r, col[h]));
  const items = [];
  for (let r = hr + 1; r <= R.e.r; r++) {
    const name = String(at(r, 'tên hàng') ?? '').trim();
    if (name) items.push({ name, code: String(at(r, 'mã hàng') ?? '').trim(), unit: norm(at(r, 'đvt')), qty: num(at(r, 'số lượng')) || 0, price: num(at(r, 'đơn giá')) });
  }
  return { items };
}

/* So một dòng dự toán với hàng đã mua: chua | xacnhan | thieu | lo | du */
function doiChieu(h, items) {
  const tim = re => items.filter(i => re.test(norm(i.code + ' ' + i.name)));
  const hits = tim(h.khop);
  const mua = hits.reduce((s, i) => s + i.qty * (h.cuon && i.unit === 'cuộn' ? h.cuon : 1), 0);
  // tiền đã mua (theo đơn giá ghi trong sheet Nhập); null nếu có dòng chưa ghi đơn giá
  const daChi = hits.some(i => i.price == null) ? null : hits.reduce((s, i) => s + i.qty * i.price, 0);
  let tt = 'chua';
  if (hits.length) tt = h.lo ? 'lo' : mua >= h.sl ? 'du' : 'thieu';
  else if (h.tuong && tim(h.tuong).length) tt = 'xacnhan';
  return { ...h, tt, mua, daChi, hits, tien: h.sl * h.gia, thieu: Math.max(0, h.sl - mua) };
}

if (typeof module !== 'undefined' && module.exports) module.exports = { buildModel, doiChieu };

/* ================= Giao diện ================= */
if (typeof window !== 'undefined') (() => {
  const $ = s => document.querySelector(s);
  const reduceMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const TABS = ['han-muc', 'chua-mua'];
  const state = { data: null, sig: '', tab: null, search: '', modified: null };

  /* ---- Hạt sáng chuyển động trên nền ---- */
  function particles() {
    const cv = $('#particles');
    if (reduceMotion || !cv.getContext) return;
    const ctx = cv.getContext('2d');
    let w, h, dots;
    const resize = () => {
      w = cv.width = innerWidth * devicePixelRatio; h = cv.height = innerHeight * devicePixelRatio;
      const n = Math.round(Math.min(70, innerWidth / 22));
      dots = Array.from({ length: n }, () => ({
        x: Math.random() * w, y: Math.random() * h, r: (Math.random() * 1.6 + .6) * devicePixelRatio,
        vx: (Math.random() - .5) * .25 * devicePixelRatio, vy: (Math.random() - .5) * .25 * devicePixelRatio, p: Math.random() * Math.PI * 2,
      }));
    };
    resize(); addEventListener('resize', resize);
    const tick = () => {
      if (!document.hidden) {
        ctx.clearRect(0, 0, w, h);
        for (const d of dots) {
          d.x = (d.x + d.vx + w) % w; d.y = (d.y + d.vy + h) % h; d.p += .02;
          const a = .25 + Math.sin(d.p) * .2;
          ctx.beginPath(); ctx.arc(d.x, d.y, d.r, 0, Math.PI * 2);
          ctx.fillStyle = `rgba(124,240,61,${a})`; ctx.shadowColor = '#7cf03d'; ctx.shadowBlur = 8 * devicePixelRatio; ctx.fill();
        }
      }
      requestAnimationFrame(tick);
    };
    tick();
  }

  let toastTimer;
  function toast(msg) {
    const t = $('#toast'); t.textContent = msg; t.classList.add('show');
    clearTimeout(toastTimer); toastTimer = setTimeout(() => t.classList.remove('show'), 3200);
  }
  /* ---- Tải dữ liệu ----
   * - Trên máy chủ (http/https): đọc file Excel theo CAU_HINH.nguon.
   * - Mở trực tiếp index.html (file:///): trình duyệt chặn tự đọc file, nên người dùng chọn file một lần;
   *   Chrome/Edge giữ quyền đọc file đó nên trang vẫn tự cập nhật khi Excel được lưu.
   */
  const isLocal = location.protocol === 'file:';
  let handle = null, pickedFile = null;

  /* data.js (tạo bởi cap_nhat_du_lieu.py) chứa sẵn nội dung file Excel -> mở trực tiếp index.html vẫn có dữ liệu */
  function fromDataJs() {
    const d = window.TON_KHO_XLSX;
    if (!d || !d.b64) return null;
    const bin = atob(d.b64), u = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return { buf: u.buffer, modified: d.modified ? new Date(d.modified) : null };
  }
  function reloadDataJs() {                          // nạp lại data.js để thấy thay đổi mới
    return new Promise(resolve => {
      const s = document.createElement('script');
      s.src = 'data.js?t=' + Date.now();
      s.onload = s.onerror = () => { s.remove(); resolve(); };
      document.head.appendChild(s);
    });
  }

  async function getExcel(isAuto) {
    if (handle) { const f = await handle.getFile(); return { buf: await f.arrayBuffer(), modified: new Date(f.lastModified) }; }
    if (pickedFile) return { buf: await pickedFile.arrayBuffer(), modified: new Date(pickedFile.lastModified) };
    if (isLocal) {
      if (isAuto) await reloadDataJs();
      return fromDataJs();
    }
    let res;
    try {
      res = await fetch(encodeURI(CAU_HINH.nguon) + '?t=' + Date.now(), { cache: 'no-store' });
    } catch {
      const local = fromDataJs();
      if (local) return local;
      throw new Error('Không kết nối được tới file Excel. Kiểm tra mạng hoặc máy chủ rồi tải lại trang.');
    }
    if (!res.ok) { const local = fromDataJs(); if (local) return local; }
    if (res.status === 404) throw new Error(`Không tìm thấy file Excel tại "${CAU_HINH.nguon}". File "Tồn kho.xlsx" phải nằm ngay bên ngoài thư mục Script.`);
    if (!res.ok) throw new Error(`Không đọc được file Excel (lỗi ${res.status}).`);
    const lm = res.headers.get('Last-Modified');
    return { buf: await res.arrayBuffer(), modified: lm ? new Date(lm) : null };
  }

  async function pickFile() {
    if (window.showOpenFilePicker) {
      try {
        [handle] = await window.showOpenFilePicker({
          types: [{ description: 'File Excel', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx', '.xlsm'] } }],
        });
        await load(false);
      } catch (e) { if (e.name !== 'AbortError') toast('Không mở được file: ' + e.message); }
    } else {
      $('#fileInput').click();                       // trình duyệt khác: chọn file thường (không tự cập nhật)
    }
  }

  async function load(isAuto) {
    try {
      if (!window.XLSX || !window.DU_TOAN) throw new Error('Không tải được thư viện. Kiểm tra kết nối Internet rồi tải lại trang.');
      const got = await getExcel(isAuto);
      if (!got) { $('#localBox').hidden = false; return; }
      $('#localBox').hidden = true;
      let model;
      try { model = buildModel(got.buf); }
      catch (e) { if (isAuto) return; throw e; }     // Excel đang lưu dở – lần sau đọc lại
      if (got.modified) state.modified = got.modified;
      const sig = JSON.stringify(model.items);
      if (sig === state.sig) return;
      state.sig = sig; state.data = model;
      $('#errorBox').hidden = true;
      renderFooter();
      if (!state.tab) route(); else renderTab(state.tab, false);
      if (isAuto) toast('Dữ liệu vừa cập nhật');
    } catch (e) {
      console.error(e);
      if (!state.data && !isAuto) { $('#errorBox').textContent = e.message; $('#errorBox').hidden = false; }
    } finally {
      $('#state').hidden = true;
    }
  }

  function renderFooter() {
    const d = state.modified;
    $('#updated').textContent = d && !isNaN(d)
      ? `cập nhật lúc ${d.toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' })} ${fmtDate(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()))}`
      : '–';
  }

  /* ---- Điều hướng tab (#han-muc, #chua-mua) ---- */
  function route() {
    const tab = location.hash.replace('#', '');
    showTab(TABS.includes(tab) ? tab : 'han-muc');
  }
  function showTab(tab) {
    const changed = tab !== state.tab;
    state.tab = tab;
    TABS.forEach(t => { $('#tab-' + t).hidden = t !== tab; });
    document.querySelectorAll('#nav a').forEach(a => a.classList.toggle('active', a.dataset.tab === tab));
    moveInk();
    $('#nav').classList.remove('active'); $('.menu-icon').setAttribute('aria-expanded', 'false');
    renderTab(tab, changed);
    if (changed) scrollTo({ top: 0, behavior: reduceMotion ? 'auto' : 'smooth' });
  }
  function moveInk() {
    const nav = $('#nav'), a = nav.querySelector('a.active'), ink = $('.nav-ink');
    if (!a || !ink || !a.offsetWidth) return;
    const first = !nav.classList.contains('ink-ready');
    if (first) nav.classList.add('no-anim');          // lần đầu: đặt nền xanh vào chỗ ngay, không trượt
    ink.style.width = a.offsetWidth + 'px';
    ink.style.transform = `translateX(${a.offsetLeft}px)`;
    nav.classList.add('ink-ready');
    if (first) { void ink.offsetWidth; nav.classList.remove('no-anim'); }
  }
  function renderTab(tab, animate) {
    const sec = $('#tab-' + tab);
    if (animate) { sec.classList.remove('enter'); void sec.offsetWidth; sec.classList.add('enter'); }
    if (!state.data) return;
    if (tab === 'han-muc') renderHanMuc(); else renderChuaMua();
  }

  const vnd = v => new Intl.NumberFormat('vi-VN').format(Math.round(v));
  const sl = (v, dvt) => `${vnd(v)} ${dvt}`;
  const tenO = h => `<td class="cell-name">${esc(h.ten)}${h.ma ? `<span class="code">${esc(h.ma)}</span>` : ''}</td>`;
  const bang = (dau, than, cot) => `<thead><tr>${dau}</tr></thead><tbody>${than || `<tr class="empty-row"><td colspan="${cot}">Không có mặt hàng</td></tr>`}</tbody>`;

  const doiChieuHet = () => window.DU_TOAN.map(n => ({ nhom: n.nhom, hang: n.hang.map(h => doiChieu(h, state.data.items)) }));
  const oTong = (el, ds) => { el.innerHTML = ds.map(([a, b, k], i) => `<div class="${k || ''}" style="--i:${i}"><span>${a}</span><strong>${b}</strong></div>`).join(''); };
  const cong = (ds, k) => ds.reduce((s, x) => s + x[k], 0);
  const thanh = (v, cls = '') => `<div class="progress-wrap ${cls}"><span style="width:${Math.min(100, v * 100)}%"></span></div><small class="progress-label">${(v * 100).toLocaleString('vi-VN', { maximumFractionDigits: 1 })}%</small>`;

  /* ---- Tab: Đối chiếu hạn mức ---- */
  function renderHanMuc() {
    const G = window.TONG_GOI, all = doiChieuHet().flatMap(n => n.hang);
    const ds = all.filter(h => h.tt === 'du' || h.tt === 'thieu');
    const vuot = ds.filter(h => h.mua > h.sl), coGia = ds.filter(h => h.daChi != null);
    oTong($('#totHanMuc'), [
      ['Dự toán vật tư (chưa VAT)', `${vnd(cong(G, 'vatTu'))} đ`, 'grand-total'],
      ['Vượt số lượng', `${vuot.length} mặt hàng`, vuot.length ? 'warn' : ''],
      ['Vượt tiền', `${coGia.filter(h => h.daChi > h.tien).length} / ${coGia.length} món có đơn giá`],
    ]);
    $('#tblHanMuc').innerHTML = bang('<th class="cell-name">Vật tư</th><th class="num">Dự toán</th><th class="num">Đã mua</th><th class="num">Còn / vượt</th><th>Tiến độ SL</th><th class="val">Hạn mức tiền (đ)</th><th class="val">Tiền đã mua (đ)</th><th class="val">Còn hạn mức (đ)</th><th>Tiến độ tiền</th><th class="val">Tiền phần thiếu (đ)</th>',
      [...ds].sort((a, b) => b.mua / b.sl - a.mua / a.sl).map(h => {
        const qua = h.mua > h.sl, co = h.daChi != null;
        return `<tr>${tenO({ ...h, ma: [h.ma, h.ghiChu].filter(Boolean).join(' · ') })}<td class="num">${sl(h.sl, h.dvt)}</td><td class="num">${sl(h.mua, h.dvt)}</td>
          <td class="num"><span class="status-pill ${qua ? 'status-over' : 'status-ok'}">${qua ? 'Vượt' : 'Còn'} ${sl(Math.abs(h.sl - h.mua), h.dvt)}</span></td><td>${thanh(h.mua / h.sl, qua ? 'over-progress' : '')}</td>
          <td class="val">${vnd(h.tien)}</td><td class="val">${co ? vnd(h.daChi) : 'Chưa ghi giá'}</td><td class="val">${co ? vnd(h.tien - h.daChi) : '–'}</td>
          <td>${co ? thanh(h.daChi / h.tien, 'money-progress') : '–'}</td><td class="val remaining">${h.thieu ? vnd(h.thieu * h.gia) : '–'}</td></tr>`;
      }).join('')
      + (coGia.length ? `<tr class="group-row"><td class="cell-name">Cộng ${coGia.length} mặt hàng có đơn giá</td><td colspan="4"></td><td class="val">${vnd(cong(coGia, 'tien'))}</td><td class="val">${vnd(cong(coGia, 'daChi'))}</td><td class="val">${vnd(cong(coGia, 'tien') - cong(coGia, 'daChi'))}</td><td></td><td class="val">${vnd(coGia.reduce((s, h) => s + h.thieu * h.gia, 0))}</td></tr>` : ''), 10);

    const dongGoi = (ten, a, b, k = '') => `<tr class="${k}"><td class="cell-name">${esc(ten)}</td><td class="val">${vnd(a)}</td><td class="val">${vnd(b)}</td><td class="val">${vnd(a + b)}</td><td class="val">${vnd((a + b) * 1.08)}</td></tr>`;
    $('#tblGoi').innerHTML = bang('<th class="cell-name">Hạng mục</th><th class="val">Vật tư (đ)</th><th class="val">Nhân công (đ)</th><th class="val">Trước VAT (đ)</th><th class="val">Sau VAT 8% (đ)</th>',
      G.map(g => dongGoi(g.goi, g.vatTu, g.nhanCong)).join('') + dongGoi('Tổng cộng', cong(G, 'vatTu'), cong(G, 'nhanCong'), 'group-row'), 5);
  }

  /* ---- Tab: Chưa mua ---- */
  function renderChuaMua() {
    const nhom = doiChieuHet();
    const all = nhom.flatMap(n => n.hang), loc = tt => all.filter(h => h.tt === tt);
    const tong = ds => ds.reduce((s, h) => s + h.tien, 0);
    const dong = ds => ds.reduce((s, h) => s + (h.dong || 1), 0);
    const chua = loc('chua');
    const thieu = loc('thieu'), tienThieu = thieu.reduce((s, h) => s + h.thieu * h.gia, 0);
    oTong($('#totChua'), [
      ['Chưa mua', `${dong(chua)} / ${dong(all)} dòng · ${vnd(tong(chua))} đ`],
      ['Phần còn thiếu của hàng đã mua một phần', `<a href="#han-muc" title="Xem ở tab Đối chiếu hạn mức">${thieu.length} mặt hàng · ${vnd(tienThieu)} đ ›</a>`, 'link'],
      ['Tổng ngân sách còn phải mua (chưa VAT)', `${vnd(tong(chua) + tienThieu)} đ`, 'grand-total'],
    ]);
    const nhomTT = [['Chưa mua', 'chua'], ['Cần xác nhận', 'xacnhan'], ['Mua chưa đủ số lượng', 'thieu'], ['Vật tư phụ tính theo lô, đã mua một số món', 'lo'], ['Đã mua đủ hoặc vượt', 'du']];
    $('#tblTongKet').innerHTML = bang('<th class="cell-name">Tình trạng</th><th class="num">Số dòng dự toán</th><th class="val">Giá trị dự toán (đ)</th>',
      nhomTT.map(([t, k]) => `<tr><td class="cell-name">${t}</td><td class="num">${dong(loc(k))}</td><td class="val">${vnd(tong(loc(k)))}</td></tr>`).join('')
      + `<tr class="group-row"><td class="cell-name">Tổng vật tư theo báo giá revise 10</td><td class="num">${dong(all)}</td><td class="val">${vnd(tong(all))}</td></tr>`, 3);

    const q = norm(state.search);
    const hop = n => h => h.tt === 'chua' && (!q || norm(`${h.ten} ${h.ma} ${n}`).includes(q));
    $('#tblChua').innerHTML = bang('<th class="cell-name">Mặt hàng</th><th class="num">Số lượng</th><th class="val">Đơn giá dự toán</th><th class="val">Thành tiền (đ)</th>',
      nhom.map(n => ({ ...n, hang: n.hang.filter(hop(n.nhom)) })).filter(n => n.hang.length).map(n =>
        `<tr class="group-row"><td class="cell-name">${esc(n.nhom)}</td><td class="num">${n.hang.length} mặt hàng</td><td></td><td class="val">${vnd(tong(n.hang))}</td></tr>`
        + n.hang.map(h => `<tr>${tenO(h)}<td class="num">${sl(h.sl, h.dvt)}</td><td class="val">${vnd(h.gia)}</td><td class="val">${vnd(h.tien)}</td></tr>`).join('')).join(''), 4);

    $('#tblXacNhan').innerHTML = bang('<th class="cell-name">Mặt hàng dự toán</th><th class="num">Số lượng</th><th class="val">Thành tiền (đ)</th><th>Cần kiểm tra</th>',
      loc('xacnhan').map(h => `<tr>${tenO(h)}<td class="num">${sl(h.sl, h.dvt)}</td><td class="val">${vnd(h.tien)}</td><td class="cell-note">${esc(h.ghiChu)}</td></tr>`).join(''), 4);

    $('#tblLo').innerHTML = bang('<th class="cell-name">Mặt hàng</th><th class="val">Dự toán (đ)</th><th>Hàng liên quan đã mua</th>',
      loc('lo').map(h => `<tr>${tenO(h)}<td class="val">${vnd(h.tien)}</td><td class="cell-note">${esc([...new Set(h.hits.map(i => i.name))].join(', '))}</td></tr>`).join(''), 3);

    // nhãn cột cho từng ô, dùng khi điện thoại hiện mỗi dòng thành một thẻ (xem style.css)
    document.querySelectorAll('#tab-chua-mua table').forEach(t => {
      const nhan = [...t.querySelectorAll('thead th')].map(th => th.textContent);
      t.querySelectorAll('tbody tr:not(.empty-row)').forEach(tr => [...tr.children].forEach((td, i) => { td.dataset.nhan = nhan[i]; }));
    });
  }

  /* ---- Sự kiện ---- */
  function bind() {
    addEventListener('hashchange', route);
    addEventListener('resize', moveInk);
    $('.menu-icon').addEventListener('click', () => {
      const open = $('#nav').classList.toggle('active');
      $('.menu-icon').setAttribute('aria-expanded', String(open));
    });
    $('#timChua').addEventListener('input', e => { state.search = e.target.value; if (state.data) renderChuaMua(); });
    document.addEventListener('visibilitychange', () => { if (!document.hidden && state.data) load(true); });
    $('#pickBtn').addEventListener('click', pickFile);
    $('#fileInput').addEventListener('change', e => {
      pickedFile = e.target.files[0] || null;
      if (pickedFile) load(false);
    });
    if (document.fonts) document.fonts.ready.then(moveInk);
    addEventListener('load', moveInk);
  }

  bind();
  route();
  particles();
  load(false);
  setInterval(() => { if (!document.hidden) load(true); }, Math.max(15, CAU_HINH.tuCapNhatGiay) * 1000);
})();
