'use strict';
/* =========================================================
   最近開いたファイル：「ファイルを見る」で開いたファイルの写しを、この端末の中（IndexedDB）にしまっておく。
   ツール箱の最初の画面と「ファイルを見る」に並べて、タップ1回で開けるようにする。
   ・固定（よく使う）にしたものは、自動では消えない
   ・固定していないものは、新しい順に MAX_KEEP 個・合計 MAX_TOTAL まで（古いものから消える）
   ・1つが MAX_ONE より大きいファイルは、しまわない
   js/common.js を先に読む
   ========================================================= */
const Recent = (() => {
  const DB = 'file-tools-recent', STORE = 'files', OFF_KEY = 'file-tools.recent.off';
  const MAX_KEEP = 8, MAX_ONE = 100 * 1024 * 1024, MAX_TOTAL = 300 * 1024 * 1024;
  let dbp = null;
  function db() {
    return dbp || (dbp = new Promise((res, rej) => {
      const r = indexedDB.open(DB, 1);
      r.onupgradeneeded = () => r.result.createObjectStore(STORE, { keyPath: 'id', autoIncrement: true });
      r.onsuccess = () => res(r.result);
      r.onerror = () => { dbp = null; rej(r.error); };
    }));
  }
  async function tx(mode, fn) {
    const d = await db();
    return new Promise((res, rej) => {
      const t = d.transaction(STORE, mode), req = fn(t.objectStore(STORE));
      t.oncomplete = () => res(req && req.result);
      t.onerror = t.onabort = () => rej(t.error);
    });
  }
  const isOff = () => { try { return localStorage.getItem(OFF_KEY) === '1'; } catch (e) { return false; } };
  function setOff(off) { try { if (off) localStorage.setItem(OFF_KEY, '1'); else localStorage.removeItem(OFF_KEY); } catch (e) { /* 覚えられなくても動く */ } }

  // 固定したものが先、その中では新しい順
  async function list() {
    try {
      const all = await tx('readonly', s => s.getAll());
      return all.sort((a, b) => (b.pinned ? 1 : 0) - (a.pinned ? 1 : 0) || b.time - a.time);
    } catch (e) { return []; }
  }
  const get = id => tx('readonly', s => s.get(id)).catch(() => null);
  const remove = id => tx('readwrite', s => s.delete(id));
  async function update(id, change) {
    const r = await get(id);
    if (!r) return null;
    Object.assign(r, change);
    await tx('readwrite', s => s.put(r));
    return r;
  }
  // 開いたファイルをしまう（同じ名前・同じ大きさのものがあれば、中身を新しいものに替えて、いちばん上へ）。しまったものの id を返す
  async function add(file, name) {
    if (isOff() || !file || !file.size || file.size > MAX_ONE) return null;
    try {
      name = name || file.name || '名前なし';
      const all = await list(), same = all.find(r => r.name === name && r.size === file.size);
      const rec = { name, size: file.size, type: file.type || '', time: Date.now(), pinned: same ? same.pinned : false, blob: file.slice(0, file.size, file.type) };
      if (same) rec.id = same.id;
      const id = await tx('readwrite', s => s.put(rec));
      await trim();
      return id;
    } catch (e) { console.warn(e); return null; }
  }
  // 固定していないものを、数と合計の大きさの上限までに減らす
  async function trim() {
    const free = (await list()).filter(r => !r.pinned);
    let total = 0;
    for (let i = 0; i < free.length; i++) {
      total += free[i].size;
      if (i >= MAX_KEEP || (i > 0 && total > MAX_TOTAL)) await remove(free[i].id);
    }
  }
  async function pin(id, on) {
    const r = await update(id, { pinned: !!on });
    // 固定したものは、端末の空きが減っても勝手に消されにくいように頼む（断られても動く）
    if (on && navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
    if (!on) await trim();
    return r;
  }
  // しまったものをファイルに戻す（フォルダごと入れたものは、フォルダつきの名前を _path に）
  function toFile(r) {
    const f = new File([r.blob], r.name.split('/').pop(), { type: r.type });
    if (r.name.includes('/')) f._path = r.name;
    return f;
  }

  /* ---------- 一覧の表示（最初の画面と「ファイルを見る」で同じもの） ---------- */
  const EXT_COLOR = { pdf: '#e5534b', docx: '#2f6fed', docm: '#2f6fed', xlsx: '#2f9e6e', xlsm: '#2f9e6e', csv: '#2f9e6e', pptx: '#d9661c', ppsx: '#d9661c', pptm: '#d9661c', zip: '#8a6d3b' };
  const IMG = /^(jpe?g|jfif|png|gif|webp|bmp|svg|avif|heic|heif)$/, AV = /^(mp4|m4v|mov|webm|mkv|mp3|m4a|wav|flac|ogg|opus|aac)$/;
  function ago(t) {
    const m = Math.floor((Date.now() - t) / 60000);
    if (m < 1) return 'たった今';
    if (m < 60) return `${m} 分前`;
    if (m < 60 * 24) return `${Math.floor(m / 60)} 時間前`;
    if (m < 60 * 24 * 30) return `${Math.floor(m / 60 / 24)} 日前`;
    const d = new Date(t);
    return `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`;
  }
  const STAR = '<path d="M12 3l2.7 5.6 6.1.8-4.5 4.3 1.1 6.1L12 16.9 6.6 19.8l1.1-6.1-4.5-4.3 6.1-.8z"/>';
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };

  // host の中に一覧を描く。onOpen(記録) はタップされたとき。1つもなければ host を隠す
  async function render(host, { onOpen, onChange } = {}) {
    const items = await list();
    host.textContent = '';
    host.hidden = !items.length;
    if (!items.length) return items;
    const head = el('div', 'rc-head');
    head.appendChild(el('b', null, '最近開いたファイル'));
    head.appendChild(el('span', 'rc-sub', 'タップですぐ開けます'));
    host.appendChild(head);
    const ul = el('div', 'rc-list');
    for (const r of items) {
      const ext = ((/\.([^./\\]+)$/.exec(r.name) || [])[1] || '').toLowerCase();
      const row = el('div', 'rc-item' + (r.pinned ? ' pinned' : ''));
      const open = el('button', 'rc-open');
      open.type = 'button';
      const badge = el('span', 'rc-ext', (ext || '?').slice(0, 4).toUpperCase());
      badge.style.background = EXT_COLOR[ext] || (IMG.test(ext) ? '#0f8a8a' : AV.test(ext) ? '#7c5cdb' : '#5b6474');
      const txt = el('span', 'rc-txt');
      txt.appendChild(el('span', 'rc-name', r.name.split('/').pop()));
      txt.appendChild(el('span', 'rc-meta', `${r.pinned ? '固定・' : ''}${fmtSize(r.size)}・${ago(r.time)}`));
      open.append(badge, txt);
      open.addEventListener('click', () => onOpen && onOpen(r));
      const star = el('button', 'rc-btn rc-star');
      star.type = 'button'; star.innerHTML = SVG(STAR, 18);
      star.setAttribute('aria-pressed', !!r.pinned);
      star.title = r.pinned ? '固定をやめる' : '固定する（よく使うもの。自動では消えなくなります）';
      star.setAttribute('aria-label', `${r.name} を${r.pinned ? '固定からはずす' : '固定する'}`);
      star.addEventListener('click', async () => {
        await pin(r.id, !r.pinned);
        toast(r.pinned ? '固定をやめました' : '固定しました。いつも上に出て、自動では消えません');
        await render(host, { onOpen, onChange }); if (onChange) onChange();
      });
      const del = el('button', 'rc-btn rc-del');
      del.type = 'button'; del.innerHTML = SVG('<path d="M18 6 6 18M6 6l12 12"/>', 16);
      del.title = 'この一覧から消す（元のファイルは消えません）';
      del.setAttribute('aria-label', `${r.name} を一覧から消す`);
      del.addEventListener('click', async () => {
        await remove(r.id);
        toast('一覧から消しました（元のファイルはそのままです）');
        await render(host, { onOpen, onChange }); if (onChange) onChange();
      });
      row.append(open, star, del);
      ul.appendChild(row);
    }
    host.appendChild(ul);
    host.appendChild(el('p', 'rc-note', `開いたときの写しを、この端末の中にしまっています（どこにも送りません）。元のファイルをあとで書きかえても、ここのものは前のままなので、そのときは開き直してください。☆で固定したもの以外は、新しい ${MAX_KEEP} 個だけ残ります（${fmtSize(MAX_ONE)} より大きいファイルは、しまいません）。`));
    return items;
  }

  return { list, get, add, remove, pin, update, render, toFile, isOff, setOff, MAX_KEEP, MAX_ONE };
})();
