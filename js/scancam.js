'use strict';
// =========================================================
// スキャン補正の「ページの中のカメラ」（自動シャッター）
//   書類のふちを見つけて枠で見せる。書類の4辺が全部見えて、スマホが止まって、ピントが合ったら自動で撮る（ボタンでも撮れる）。
//   撮った写真は File にして onShot に渡す（file.scanHint に、撮影中に見つけた四隅を写真の割合で付ける）。
//   onShot は { image(canvas), text, undo } を返す Promise を返せる。返したら「撮った写真の確認」を出す。
//   続けて何枚でも撮れる（single なら1枚で閉じる）。
//   使うもの：js/common.js（$, toast, newCanvas, encodeCanvas）、js/scan.js（Scan）
// =========================================================
const ScanCam = (() => {
  const AUTO_KEY = 'scan-cam-auto';
  const TICK_MS = 100;        // 映像を調べる間かく
  const STEADY_MS = 900;      // これだけ止まっていたら、自動で撮る
  const READY_N = 3;          // 書類の四隅が、続けてこの回数（0.35 秒ごとに調べる）同じ所に見えたら「見つかった」
  const MIN_AREA = 0.15;      // 書類が画面のこの割合より小さいと「近づいてください」
  const MAX_PHOTO = 4032;     // 写真の長い辺の上限（5000 万画素などの大きな写真は、読むのも補正するのも重いので）
  const MOTION_T = 2.5;       // 小さく縮めた映像の、前のコマとの明るさの差（平均）。これ未満なら「止まっている」
  const GYRO_T = 10;          // スマホの回転の速さ（度/秒）。これ未満なら「止まっている」（取れる機種だけ）
  const CHANGE_T = 9;         // 前に撮ったときの映像との差。これを超えたら「次のページになった」とみなす
  const BLUR_MAX = 2.6;       // 映像のぼやけ（Scan.measureBlur の blur）。これより大きいと「ピントが合っていない」
  const WAIT_MAX = 2000;      // シャッターを押してから、止まるのを待つ長さ。過ぎたらそのまま撮る
  const TRIES = 3;            // ぶれていたら撮り直す回数（はじめの1枚を入れて）
  const DARK_LUM = 70;        // 映像の明るさ（0〜255 の平均）。これより暗いと「暗い」
  const DARK_FPS = 16;        // 映像のコマ数（毎秒）。暗いとスマホはコマを減らして長く光を取り込む（＝ぶれやすい）
  const el = id => document.getElementById(id);
  const st = {
    stream: null, track: null, caps: {}, ic: null, photoSettings: null, timer: 0, onShot: null, single: false,
    small: null, prevSig: null, steadySince: 0, gyro: 0, gyroAt: 0, lastDetect: 0, dets: [], quad: null, quadSeen: 0,
    widths: [], lastShotSig: null, armed: true, busy: false, count: 0, auto: true, focus: null, pushed: false, gen: 0,
    pending: 0, rate: null, warn: Infinity, darkTicks: 0, darkOn: false, frames: [],
    lastFull: null, lostSince: 0, reviewing: false, lastReview: null, docSt: 'none',
  };
  try { st.auto = localStorage.getItem(AUTO_KEY) !== 'off'; } catch (e) { /* 既定はオン */ }

  const setStatus = t => { if (el('shStatus').textContent !== t) el('shStatus').textContent = t; };
  const setNote = t => { if (el('shNote').textContent !== t) el('shNote').textContent = t; };
  const now = () => performance.now();
  // 画面の上の小さな説明（撮り方のコツ）。暗いときは、その注意に変わる
  //   lost：しばらく書類のふちが見つからないとき（シャッターで撮れることを知らせる）
  function noteText(dark, lost) {
    if (dark) return '暗いと、ぶれやすくなります。' + (st.caps.torch && el('shTorch').getAttribute('aria-pressed') !== 'true' ? '右下の「ライト」をつけるか、明るい所で撮ってください。' : 'できれば明るい所で撮ってください。');
    if (lost && st.auto) return '枠がうまく合わないときは、シャッターボタンで撮れます（四隅はあとで直せます）。紙の下に暗い色の物を敷くと、ふちが見つかりやすくなります。';
    return (st.auto ? '書類の4つのふちが全部写って、止まると自動で撮ります。' : 'シャッターを押すと、止まった瞬間に撮ります。')
      + (st.caps.focusMode ? '画面をタップすると、そこにピントを合わせます。' : '');
  }

  /* ---------- 開く・閉じる ---------- */
  //   rate(file) … 撮った写真のぶれの大きさを返す（なくてもよい）。warn 以上なら、もう一度撮る
  async function open({ onShot, single = false, rate = null, warn = Infinity } = {}) {
    if (st.stream) return;
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) { toast('このブラウザではカメラを使えません'); return false; }
    const gen = ++st.gen;
    Object.assign(st, { onShot, single, rate, warn, count: 0, armed: true, lastShotSig: null, prevSig: null, steadySince: 0, dets: [], quad: null, widths: [], focus: null, busy: false, pending: 0, darkTicks: 0, darkOn: false, frames: [],
      lastFull: null, lostSince: 0, reviewing: false, lastReview: null, docSt: 'none' });
    el('shDone').textContent = single ? 'やめる' : '完了';
    el('shLast').hidden = true;
    el('shReview').hidden = true;
    el('shTorch').hidden = true; el('shTorch').setAttribute('aria-pressed', 'false');
    el('shAuto').setAttribute('aria-pressed', String(st.auto));
    el('shShutter').disabled = true;
    setStatus('カメラを準備しています…');
    el('shoot').hidden = false;
    document.body.style.overflow = 'hidden';
    // スマホの「戻る」でページから出てしまわないよう、履歴を1つ足しておく（戻る＝カメラを閉じる）
    try { history.pushState({ scanCam: 1 }, ''); st.pushed = true; } catch (e) { st.pushed = false; }
    // ImageCapture（高画質の写真）が使えるなら映像はふつうの大きさ、使えないなら映像の1コマを写真にするので大きめに
    const big = !('ImageCapture' in window);
    const size = big ? { width: { ideal: 3840 }, height: { ideal: 2160 } } : { width: { ideal: 1920 }, height: { ideal: 1080 } };
    let stream;
    try {
      stream = await navigator.mediaDevices.getUserMedia({ audio: false, video: { facingMode: { ideal: 'environment' }, ...size } });
    } catch (e) {
      close();
      toast(e.name === 'NotAllowedError' ? 'カメラの使用が許可されていません。アドレスバーの左のマークから許可できます'
        : e.name === 'NotFoundError' || e.name === 'OverconstrainedError' ? 'カメラが見つかりませんでした'
        : 'カメラを開けませんでした（ほかのアプリが使っているかもしれません）');
      return false;
    }
    if (gen !== st.gen || el('shoot').hidden) { stream.getTracks().forEach(t => t.stop()); return false; } // 準備中に閉じられた
    st.stream = stream;
    st.track = stream.getVideoTracks()[0];
    st.caps = (st.track && st.track.getCapabilities) ? st.track.getCapabilities() : {};
    const v = el('shVideo');
    v.srcObject = stream;
    try { await v.play(); } catch (e) { /* 自動再生できなくても、映像は出る */ }
    // ピントは「ずっと合わせ続ける」に（できる機種だけ）
    if (st.caps.focusMode && st.caps.focusMode.includes('continuous')) st.track.applyConstraints({ advanced: [{ focusMode: 'continuous' }] }).catch(() => {});
    el('shTorch').hidden = !st.caps.torch;
    st.ic = null; st.photoSettings = null;
    if ('ImageCapture' in window && st.track) {
      try { st.ic = new ImageCapture(st.track); } catch (e) { st.ic = null; }
    }
    el('shShutter').disabled = false;
    setNote(noteText(false));
    window.addEventListener('devicemotion', onMotion);
    watchFps(v, gen);
    layout();
    tick();
    return true;
  }
  // 映像のコマ数を数える（暗いと減る）。数えられないブラウザでは何もしない
  function watchFps(v, gen) {
    if (!v.requestVideoFrameCallback) return;
    const cb = (t, meta) => {
      if (gen !== st.gen) return;
      const f = st.frames; f.push([t, meta && meta.presentedFrames]);
      while (f.length > 2 && t - f[0][0] > 2000) f.shift();
      v.requestVideoFrameCallback(cb);
    };
    v.requestVideoFrameCallback(cb);
  }
  function fps() {
    const f = st.frames;
    if (f.length < 3) return Infinity;
    const a = f[0], b = f[f.length - 1], dt = (b[0] - a[0]) / 1000;
    if (dt < 1.5) return Infinity;
    // 描けなかったコマも数える（このページが忙しくてコマを飛ばしても、暗いとまちがえない）
    const n = Number.isFinite(a[1]) && Number.isFinite(b[1]) && b[1] > a[1] ? b[1] - a[1] : f.length - 1;
    return n / dt;
  }
  function close(fromHistory) {
    st.gen++;
    clearTimeout(st.timer); st.timer = 0;
    window.removeEventListener('devicemotion', onMotion);
    if (st.stream) st.stream.getTracks().forEach(t => t.stop());
    st.stream = st.track = st.ic = null;
    el('shVideo').srcObject = null;
    el('shoot').hidden = true;
    el('shReview').hidden = true; st.reviewing = false; st.lastReview = null;
    document.body.style.overflow = '';
    if (st.pushed) { st.pushed = false; if (!fromHistory) history.back(); }
  }
  window.addEventListener('popstate', () => { if (!el('shoot').hidden) { st.pushed = false; close(true); } });
  // ほかのアプリに切り替えたらカメラを止める（電池とプライバシーのため）。撮った写真はそのまま
  document.addEventListener('visibilitychange', () => { if (document.hidden && !el('shoot').hidden) close(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && !el('shoot').hidden) close(); });

  function onMotion(e) {
    const r = e.rotationRate; if (!r) return;
    const m = Math.hypot(r.alpha || 0, r.beta || 0, r.gamma || 0);
    if (Number.isFinite(m)) { st.gyro = m; st.gyroAt = now(); }
  }

  /* ---------- 画面の大きさ合わせ ---------- */
  // 映像の縦横比のまま、画面に収まる大きさにする（枠を描く canvas も同じ大きさ）
  function layout() {
    const v = el('shVideo'), view = el('shView'), box = el('shBox');
    const vw = v.videoWidth || 3, vh = v.videoHeight || 4, W = view.clientWidth, H = view.clientHeight;
    if (!W || !H) return;
    const ar = vw / vh, bw = Math.min(W, H * ar), bh = bw / ar;
    box.style.width = Math.round(bw) + 'px'; box.style.height = Math.round(bh) + 'px';
    const dpr = Math.min(2, window.devicePixelRatio || 1), c = el('shOverlay');
    c.width = Math.round(bw * dpr); c.height = Math.round(bh * dpr);
  }
  el('shVideo').addEventListener('loadedmetadata', layout);
  el('shVideo').addEventListener('resize', layout); // スマホを横にしたときなど
  window.addEventListener('resize', () => { if (!el('shoot').hidden) layout(); });
  // 上の説明の行数が変わって、映像の場所の大きさが変わったとき
  if (window.ResizeObserver) new ResizeObserver(() => { if (!el('shoot').hidden) layout(); }).observe(el('shView'));

  /* ---------- 映像を調べる ---------- */
  // 小さな絵（だいたい 40×30）の明るさ。動いたか・ページが替わったかを見るのに使う
  function signature(img) {
    const W = img.width, H = img.height, d = img.data, gw = 40, gh = Math.max(1, Math.round(40 * H / W));
    const s = new Float32Array(gw * gh), n = new Float32Array(gw * gh);
    for (let y = 0; y < H; y++) {
      const gy = Math.min(gh - 1, (y * gh / H) | 0);
      for (let x = 0; x < W; x++) {
        const g = gy * gw + Math.min(gw - 1, (x * gw / W) | 0), j = (y * W + x) * 4;
        s[g] += 0.299 * d[j] + 0.587 * d[j + 1] + 0.114 * d[j + 2]; n[g]++;
      }
    }
    for (let i = 0; i < s.length; i++) s[i] /= n[i] || 1;
    return s;
  }
  const sigDiff = (a, b) => {
    if (!a || !b || a.length !== b.length) return 99;
    let t = 0; for (let i = 0; i < a.length; i++) t += Math.abs(a[i] - b[i]);
    return t / a.length;
  };
  // 書類の見え方
  //   none：見つからない、cut：画面のはしを書類のふちの代わりにしている（はみ出している・ふちが見えにくい）、
  //   small：小さすぎる、wait：見つかったが、まだ続けて同じ所に見えていない、ok：撮ってよい
  function docState() {
    const d = st.dets, last = d[d.length - 1];
    if (!st.quad) return 'none';
    if (last && !last.full) return 'cut';
    if (last && last.area < MIN_AREA) return 'small';
    const r = d.slice(-READY_N);
    if (r.length < READY_N || r.some(x => !x || !x.full)) return 'wait';
    for (let k = 1; k < r.length; k++) {
      if (!r[k].q.every((p, i) => Math.hypot(p[0] - r[k - 1].q[i][0], p[1] - r[k - 1].q[i][1]) < 0.025)) return 'wait';
    }
    return 'ok';
  }
  const areaOf = q => {
    let a = 0;
    for (let i = 0; i < 4; i++) { const p = q[i], n = q[(i + 1) % 4]; a += p[0] * n[1] - n[0] * p[1]; }
    return Math.abs(a) / 2;
  };
  // 止まっている間に測ったぼやけのうち、いちばん小さいものに近く、それが続いていれば「ピントが合った」
  function focusState() {
    const w = st.widths;
    if (w.length < 3) return 'wait';
    const best = Math.min(...w.map(x => x.blur)), last3 = w.slice(-3).map(x => x.blur);
    if (best > BLUR_MAX) return 'blurry';
    return last3.every(b => b <= best * 1.15 + 0.3) ? 'sharp' : 'wait';
  }

  function tick() {
    if (!st.stream) return;
    const v = el('shVideo');
    // 撮っている間（st.busy）も、止まっているかだけは調べ続ける（ぶれていて撮り直すときに使う）
    if (v.readyState >= 2 && v.videoWidth) {
      try { analyze(v, st.busy); } catch (e) { console.error(e); }
    }
    if (st.stream) st.timer = setTimeout(tick, TICK_MS);
  }
  function analyze(v, passive) {
    const t = now(), vw = v.videoWidth, vh = v.videoHeight;
    const s = 320 / Math.max(vw, vh), sw = Math.max(1, Math.round(vw * s)), sh = Math.max(1, Math.round(vh * s));
    if (!st.small || st.small.width !== sw || st.small.height !== sh) { st.small = newCanvas(sw, sh); layout(); }
    const sx = st.small.getContext('2d', { willReadFrequently: true });
    sx.drawImage(v, 0, 0, sw, sh);
    const img = sx.getImageData(0, 0, sw, sh), sig = signature(img);
    // ① 止まっているか（映像の変化と、取れればスマホの回転の速さ）
    const diff = sigDiff(sig, st.prevSig); st.prevSig = sig;
    const gyroOk = !(st.gyroAt && t - st.gyroAt < 600) || st.gyro < GYRO_T;
    const still = diff < MOTION_T && gyroOk;
    if (!still) { st.steadySince = 0; st.widths = []; } else if (!st.steadySince) st.steadySince = t;
    // 前に撮ってから、ページが替わった（または大きく動いた）ら、次を撮れるようにする
    if (!st.armed && sigDiff(sig, st.lastShotSig) > CHANGE_T) st.armed = true;
    // ② 書類の四隅（0.35 秒ごと）。4辺とも本当の紙のふち（画面のはしを使っていない）かも覚えておく
    if (t - st.lastDetect > 350) {
      st.lastDetect = t;
      const r = Scan.detectDocument(img);
      const q = r.found ? r.quad.map(([x, y]) => [x / sw, y / sh]) : null;
      const full = !!q && !r.borders;
      st.dets.push(q ? { q, full, area: areaOf(q) } : null); if (st.dets.length > 5) st.dets.shift();
      if (q) { st.quadSeen = t; st.quad = st.quad ? st.quad.map((p, i) => [p[0] + (q[i][0] - p[0]) * 0.6, p[1] + (q[i][1] - p[1]) * 0.6]) : q; }
      if (full) st.lastFull = { q, t }; // 撮った写真に引き継ぐ四隅（なめらかにする前のもの）
    }
    if (st.quad && t - st.quadSeen > 900) st.quad = null;
    const ds = docState(), found = ds === 'ok';
    st.docSt = ds;
    // ふちが見つからない（はみ出している）のが 4 秒続いたら、シャッターで撮れることを知らせる
    if (ds === 'none' || ds === 'cut') { if (!st.lostSince) st.lostSince = t; } else st.lostSince = 0;
    const lost = !!st.lostSince && t - st.lostSince > 4000;
    // ③ ピント：止まっている間、書類のまん中あたりを元の細かさのまま切り出して、ぼやけを測る
    if (still) {
      const T = Math.max(64, Math.min(256, Math.round(Math.min(vw, vh) / 4)));
      const c = st.quad ? st.quad.reduce((a, p) => [a[0] + p[0] / 4, a[1] + p[1] / 4], [0, 0]) : [0.5, 0.5];
      const x0 = Math.min(vw - T, Math.max(0, Math.round(c[0] * vw - T / 2))), y0 = Math.min(vh - T, Math.max(0, Math.round(c[1] * vh - T / 2)));
      if (!st.tile) st.tile = newCanvas(T, T);
      if (st.tile.width !== T) st.tile.width = st.tile.height = T;
      const tx = st.tile.getContext('2d', { willReadFrequently: true });
      tx.drawImage(v, x0, y0, T, T, 0, 0, T, T);
      const m = Scan.measureBlur([tx.getImageData(0, 0, T, T)]);
      if (m.ok) st.widths.push({ t, blur: m.blur });
      if (st.widths.length > 12) st.widths.shift();
    }
    const fs = focusState(), stillFor = st.steadySince ? t - st.steadySince : 0;
    // 暗さ（映像の平均の明るさか、コマ数で見る。1 秒くらい続いたら注意を出す）
    let lum = 0; for (let i = 0; i < sig.length; i++) lum += sig[i];
    lum /= sig.length;
    const dark = lum < DARK_LUM || fps() < DARK_FPS;
    st.darkTicks = dark ? Math.min(20, st.darkTicks + 1) : Math.max(0, st.darkTicks - 1);
    // 1 秒くらい暗いと注意を出し、出したら、しばらく明るいままになるまで消さない（明るさが境目のとき、点いたり消えたりしないように）
    st.darkOn = st.darkOn ? st.darkTicks > 3 : st.darkTicks >= 10;
    setNote(noteText(st.darkOn, lost));
    if (passive || st.reviewing) { draw(found, 0); return; }
    // ④ シャッターボタンを押したあと：押したときの揺れがおさまって、止まった瞬間に撮る
    if (st.pending) {
      const since = t - st.pending, calm = st.steadySince ? t - Math.max(st.steadySince, st.pending + 150) : 0;
      const ready = calm >= 300 && fs !== 'blurry' && (fs === 'sharp' || calm >= 800);
      setStatus('そのまま…（止まったら撮ります）');
      if (ready || since >= WAIT_MAX) { st.pending = 0; draw(found, 1); shoot(); return; }
      draw(found, Math.min(1, since / WAIT_MAX));
      return;
    }
    // ⑤ 自動シャッター
    let progress = 0;
    if (!st.auto) setStatus('シャッターボタンで撮ってください');
    else if (!st.armed) setStatus(st.count ? '撮りました。次のページにしてください' : 'そのまま');
    else if (ds === 'none') setStatus('書類全体が入るように、少し離れてください');
    else if (ds === 'cut') setStatus('はみ出しています。少し離れてください');
    else if (ds === 'small') setStatus('もう少し近づいてください');
    else if (!found || !still) setStatus('そのまま止めてください');
    else if (fs === 'blurry') setStatus('ピントが合いません（画面をタップ）');
    else {
      progress = Math.min(1, stillFor / STEADY_MS) * (fs === 'sharp' ? 1 : 0.85);
      setStatus(fs === 'sharp' ? 'そのまま…' : 'ピントを合わせています…');
      if (fs === 'sharp' && stillFor >= STEADY_MS) { draw(found, 1); shoot(); return; }
    }
    draw(found, progress);
  }

  /* ---------- 枠・ピントの輪・シャッターの輪 ---------- */
  function draw(found, progress) {
    const c = el('shOverlay'), x = c.getContext('2d'), W = c.width, H = c.height, dpr = W / (c.clientWidth || W);
    x.clearRect(0, 0, W, H);
    if (st.quad) {
      // 青：撮れる、オレンジ：はみ出している・小さい、白：さがしている。白い紙の上でも見えるよう、黒でふちどる
      const P = st.quad.map(([u, v]) => [u * W, v * H]);
      x.beginPath(); x.moveTo(P[0][0], P[0][1]); for (let k = 1; k < 4; k++) x.lineTo(P[k][0], P[k][1]); x.closePath();
      const ready = found && progress > 0, warn = st.docSt === 'cut' || st.docSt === 'small';
      x.fillStyle = ready ? 'rgba(47,111,237,.25)' : warn ? 'rgba(255,150,0,.16)' : 'rgba(255,255,255,.12)'; x.fill();
      x.lineJoin = 'round';
      x.lineWidth = 7 * dpr; x.strokeStyle = 'rgba(0,0,0,.55)'; x.stroke();
      x.lineWidth = 3.5 * dpr; x.strokeStyle = ready ? '#4c8dff' : warn ? '#ff9a1f' : '#fff'; x.stroke();
    }
    if (st.focus && now() - st.focus.t < 1200) {
      const r = 34 * dpr, fx = st.focus.x * W, fy = st.focus.y * H;
      x.lineWidth = 2 * dpr; x.strokeStyle = '#ffd400'; x.strokeRect(fx - r, fy - r, 2 * r, 2 * r);
    }
    el('shRing').setAttribute('stroke-dashoffset', String(226.2 * (1 - progress)));
  }

  /* ---------- 撮る ---------- */
  const withTimeout = (p, ms) => Promise.race([p, new Promise((_, rej) => setTimeout(() => rej(new Error('timeout')), ms))]);
  async function takePhoto() {
    if (!st.photoSettings) {
      st.photoSettings = {};
      try {
        const pc = await withTimeout(st.ic.getPhotoCapabilities(), 3000);
        if (pc.fillLightMode && pc.fillLightMode.includes('off')) st.photoSettings.fillLightMode = 'off'; // フラッシュはテカるので使わない
        // 大きすぎる写真（新しいスマホの 5000 万画素など）は、縦横比はそのままで長い辺 MAX_PHOTO くらいにする
        const mw = pc.imageWidth && pc.imageWidth.max, mh = pc.imageHeight && pc.imageHeight.max;
        if (mw && mh && Math.max(mw, mh) > MAX_PHOTO * 1.1) {
          const k = MAX_PHOTO / Math.max(mw, mh);
          st.photoSettings.imageWidth = Math.round(mw * k); st.photoSettings.imageHeight = Math.round(mh * k);
        }
      } catch (e) { /* 分からなければ、そのまま撮る */ }
    }
    try { return await withTimeout(st.ic.takePhoto(st.photoSettings), 6000); }
    catch (e) { return await withTimeout(st.ic.takePhoto(), 6000); }
  }
  // 写真の向きが、画面の映像と違う機種があるので、映像と見比べて向きをそろえる
  function similarity(src, rot, ref) {
    const S = 48, rw = S, rh = Math.max(8, Math.round(S * ref.height / ref.width));
    const a = newCanvas(rw, rh), ax = a.getContext('2d', { willReadFrequently: true });
    ax.drawImage(ref, 0, 0, rw, rh);
    const b = newCanvas(rw, rh), bx = b.getContext('2d', { willReadFrequently: true });
    const swap = rot % 180 !== 0, w = swap ? src.height : src.width, h = swap ? src.width : src.height;
    const k = Math.max(rw / w, rh / h); // 映像の範囲（真ん中）に合わせて切り取る
    bx.translate(rw / 2, rh / 2); bx.rotate(rot * Math.PI / 180); bx.scale(k, k);
    bx.drawImage(src, -src.width / 2, -src.height / 2);
    const g = c => { const d = c.getContext('2d').getImageData(0, 0, rw, rh).data, o = new Float32Array(rw * rh); for (let i = 0; i < o.length; i++) o[i] = d[i * 4] + d[i * 4 + 1] + d[i * 4 + 2]; return o; };
    const p = g(a), q = g(b);
    let mp = 0, mq = 0; for (let i = 0; i < p.length; i++) { mp += p[i]; mq += q[i]; }
    mp /= p.length; mq /= q.length;
    let sxy = 0, sxx = 0, syy = 0;
    for (let i = 0; i < p.length; i++) { const u = p[i] - mp, v = q[i] - mq; sxy += u * v; sxx += u * u; syy += v * v; }
    return sxy / Math.sqrt(sxx * syy + 1e-9);
  }
  // 返すもの：{ file, w, h（向きを直したあとの大きさ）, score（映像との似かた。-1〜1） }
  async function orient(blob, ref, name) {
    const bmp = await createImageBitmap(blob, { imageOrientation: 'from-image' });
    try {
      const cands = (bmp.height > bmp.width) === (ref.height > ref.width) ? [0, 180] : [90, 270];
      let best = cands[0], bestScore = -Infinity;
      for (const r of cands) { const sc = similarity(bmp, r, ref); if (sc > bestScore) { bestScore = sc; best = r; } }
      const swap = best % 180 !== 0, w = swap ? bmp.height : bmp.width, h = swap ? bmp.width : bmp.height;
      if (best === 0) return { file: new File([blob], name, { type: blob.type || 'image/jpeg' }), w, h, score: bestScore };
      const c = newCanvas(w, h), x = c.getContext('2d');
      x.translate(c.width / 2, c.height / 2); x.rotate(best * Math.PI / 180); x.drawImage(bmp, -bmp.width / 2, -bmp.height / 2);
      const data = encodeCanvas(c, 'image/jpeg', 0.92);
      c.width = c.height = 0;
      return { file: new File([data], name, { type: 'image/jpeg' }), w, h, score: bestScore };
    } finally { bmp.close(); }
  }
  // 撮影中の画面（映像 vw×vh）で見つけた四隅を、写真（W×H）の上の割合に直す。
  // 写真は映像より広く写ることが多い（映像は 16:9、写真は 4:3 など）。映像は写真のまん中を切り取ったもの、とみなす
  //（similarity の見比べと同じ考え。似かたが低いときは、受け取る側で写真から探し直したものを優先する）
  function hintFor(q, vw, vh, W, H) {
    const k = Math.max(vw / W, vh / H); // 写真の 1px が、映像の何 px か
    return q.map(([u, v]) => [(W / 2 + (u - 0.5) * vw / k) / W, (H / 2 + (v - 0.5) * vh / k) / H]);
  }
  let lastBase = '', dup = 0;
  function fileName() {
    const d = new Date(), p = n => String(n).padStart(2, '0');
    const base = `カメラ_${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`;
    if (base === lastBase) dup++; else { lastBase = base; dup = 0; } // 同じ秒に撮ったら _2, _3 …
    return base + (dup ? '_' + (dup + 1) : '') + '.jpg';
  }
  // 1枚撮る（写真を撮る機能があればそれで、なければ映像の1コマ）。
  // hq（撮影中に見つけた四隅。映像の割合）があれば、写真の上の割合に直して file.scanHint に付ける
  async function capture(v, ref, name, hq) {
    const fl = el('shFlash'); fl.classList.add('on'); setTimeout(() => fl.classList.remove('on'), 60);
    if (navigator.vibrate && (!navigator.userActivation || navigator.userActivation.hasBeenActive)) navigator.vibrate(40);
    const vw = v.videoWidth, vh = v.videoHeight;
    if (st.ic) {
      try {
        const o = await orient(await takePhoto(), ref, name);
        if (hq) o.file.scanHint = { quad: hintFor(hq, vw, vh, o.w, o.h), trust: o.score };
        return o.file;
      } catch (e) { console.warn('takePhoto に失敗。映像の1コマを使います', e); st.ic = null; }
    }
    const c = newCanvas(vw, vh);
    c.getContext('2d').drawImage(v, 0, 0);
    const file = new File([encodeCanvas(c, 'image/jpeg', 0.92)], name, { type: 'image/jpeg' });
    c.width = c.height = 0;
    if (hq) file.scanHint = { quad: hq.map(p => [...p]), trust: 1 };
    return file;
  }
  // 止まるまで待つ（最大 maxMs）。撮っている間も analyze が「止まっているか」を調べ続けている
  function waitSteady(maxMs) {
    const t0 = now();
    st.steadySince = 0; st.widths = [];
    return new Promise(res => {
      const f = () => {
        const t = now();
        if (!st.stream || (st.steadySince && t - st.steadySince >= 350 && focusState() !== 'blurry') || t - t0 >= maxMs) return res();
        setTimeout(f, 50);
      };
      setTimeout(f, 50);
    });
  }
  async function shoot() {
    if (st.busy || !st.stream || st.reviewing) return;
    const gen = st.gen, v = el('shVideo'), vw = v.videoWidth, vh = v.videoHeight;
    if (!vw) return;
    st.busy = true; st.pending = 0; el('shShutter').disabled = true;
    // 今の映像（向きの見比べ・サムネイル・次のページの見分けに使う）
    const s = 320 / Math.max(vw, vh), ref = newCanvas(Math.round(vw * s), Math.round(vh * s));
    ref.getContext('2d').drawImage(v, 0, 0, ref.width, ref.height);
    const sig = signature(ref.getContext('2d').getImageData(0, 0, ref.width, ref.height));
    const name = fileName();
    // ぶれていたら、止まるのを待ってもう一度（いちばんくっきりした1枚を使う）
    let best = null;
    for (let n = 0; n < TRIES; n++) {
      if (n > 0) {
        setStatus('ぶれていたので撮り直します。そのまま…');
        await waitSteady(1500);
        if (gen !== st.gen) return;
      }
      setStatus('撮っています…');
      // 撮影中に4辺とも見えていた四隅（1.2 秒以内のもの）を、写真に引き継ぐ
      const lf = st.lastFull, hq = lf && now() - lf.t < 1200 ? lf.q : null;
      const file = await capture(v, ref, name, hq);
      if (gen !== st.gen) return; // 撮っている間に閉じられた
      let score = 0;
      if (st.rate) {
        setStatus('ぶれを確かめています…');
        try { score = await st.rate(file); } catch (e) { console.warn(e); score = 0; }
        if (gen !== st.gen) return;
      }
      if (!best || score < best.score) best = { file, score };
      if (!(score >= st.warn)) break;
    }
    const file = best.file, blurry = best.score >= st.warn;
    st.count++; st.lastShotSig = sig; st.armed = false; st.steadySince = 0; st.widths = []; st.dets = []; st.lastFull = null;
    drawLast(ref);
    if (!st.single) el('shDone').textContent = `完了（${st.count}枚）`;
    st.busy = false; el('shShutter').disabled = false;
    let res = null;
    try { res = st.onShot && st.onShot(file); } catch (e) { console.error(e); }
    if (res && typeof res.then === 'function') return showReview(ref, res, blurry, gen);
    if (blurry) toast('少しぶれています。明るい所で、両手で持って撮ると、くっきりします');
    if (st.single) close();
  }
  // 左下の小さな見本（撮った写真の縮小。縦横比はそのまま）
  function drawLast(src) {
    const last = el('shLast'), lx = last.getContext('2d'), S = last.width, k = Math.min(S / src.width, S / src.height);
    const w = src.width * k, h = src.height * k;
    lx.fillStyle = '#333'; lx.fillRect(0, 0, S, S);
    lx.drawImage(src, (S - w) / 2, (S - h) / 2, w, h);
    last.hidden = false;
  }

  /* ---------- 撮った写真の確認 ---------- */
  //   撮るたびに、仕上がり（まっすぐにして補正したもの）を大きく見せて、撮り直す・次へ・完了を選んでもらう。
  //   仕上がりができるまでは、撮った瞬間の映像を出しておく
  function showReview(ref, promise, blurry, gen) {
    const rv = { url: ref.toDataURL('image/jpeg', 0.8), text: '', ready: false, undo: null, wantUndo: false, blurry };
    st.lastReview = rv;
    openReview(rv);
    promise.then(r => {
      rv.ready = true;
      rv.undo = r && r.undo || null;
      // 仕上がりができる前に「撮り直す」が押されていたら、ここで消す（カメラを閉じたあとでも）
      if (rv.wantUndo) { rv.wantUndo = false; if (rv.undo) rv.undo(); if (r && r.image) r.image.width = r.image.height = 0; return; }
      if (gen !== st.gen) { if (r && r.image) r.image.width = r.image.height = 0; return; }
      if (!r) rv.text = '写真を読み込めませんでした。撮り直してください。';
      else {
        rv.text = r.text || '';
        if (r.image) {
          rv.url = r.image.toDataURL('image/jpeg', 0.85);
          if (st.lastReview === rv) drawLast(r.image);
          r.image.width = r.image.height = 0;
        }
      }
      if (st.reviewing && st.lastReview === rv) openReview(rv);
    }).catch(e => { console.error(e); rv.ready = true; rv.text = '仕上がりを作れませんでした。'; if (st.reviewing && st.lastReview === rv) openReview(rv); });
  }
  function openReview(rv) {
    st.reviewing = true; st.pending = 0;
    el('shRvImg').src = rv.url;
    el('shRvSpin').hidden = rv.ready;
    const t = el('shRvText'); t.textContent = '';
    const add = (s, warn) => { const b = document.createElement(warn ? 'b' : 'span'); b.textContent = s; t.appendChild(b); };
    if (!rv.ready) add('仕上がりを作っています…');
    else {
      if (rv.text) add(rv.text + ' ', true);
      if (rv.blurry) add('少しぶれています。撮り直すと、くっきりします。', true);
      if (!rv.text && !rv.blurry) add(st.single ? 'これでよければ「これにする」を押してください。' : 'これでよければ「次のページを撮る」か「完了」を押してください。');
      add(' ふちが少しずれていたら、あとで一覧の「四隅を合わせる」で直せます。');
    }
    el('shRvNext').textContent = st.single ? 'これにする' : '次のページを撮る';
    el('shRvDone').hidden = st.single;
    el('shReview').hidden = false;
  }
  function hideReview() {
    st.reviewing = false;
    el('shReview').hidden = true;
    st.steadySince = 0; st.widths = []; st.dets = [];
  }
  el('shRvNext').addEventListener('click', () => {
    if (st.single) return close();
    hideReview(); // 次のページにするまで（映像が大きく変わるまで）は撮らない
  });
  el('shRvDone').addEventListener('click', () => close());
  el('shRvRetake').addEventListener('click', () => {
    const rv = st.lastReview; if (!rv) return;
    if (rv.ready) { if (rv.undo) rv.undo(); } else rv.wantUndo = true; // 仕上がりができたら消す
    st.lastReview = null;
    st.count = Math.max(0, st.count - 1);
    if (!st.single) el('shDone').textContent = st.count ? `完了（${st.count}枚）` : '完了';
    el('shLast').hidden = true;
    st.armed = true; // 同じページをもう一度撮れるように
    hideReview();
  });
  // 左下の見本をタップすると、最後に撮った写真をもう一度確認できる
  el('shLast').addEventListener('click', () => { if (st.lastReview && !st.busy) openReview(st.lastReview); });

  /* ---------- ボタン・タップ ---------- */
  // シャッター：押したときの揺れで写真がぶれないよう、止まった瞬間に撮る（もう一度押せば、すぐ撮る）
  el('shShutter').addEventListener('click', () => {
    if (st.reviewing) return;
    st.armed = true;
    if (st.busy) return;
    if (st.pending) { shoot(); return; }
    st.pending = now(); st.steadySince = 0; st.widths = [];
    setStatus('そのまま…（止まったら撮ります）');
  });
  el('shDone').addEventListener('click', () => close());
  el('shAuto').addEventListener('click', () => {
    st.auto = !st.auto;
    el('shAuto').setAttribute('aria-pressed', String(st.auto));
    setNote(noteText(st.darkOn, false));
    try { localStorage.setItem(AUTO_KEY, st.auto ? 'on' : 'off'); } catch (e) { /* 覚えられなくても動く */ }
  });
  el('shTorch').addEventListener('click', () => {
    if (!st.track) return;
    const on = el('shTorch').getAttribute('aria-pressed') !== 'true';
    st.track.applyConstraints({ advanced: [{ torch: on }] })
      .then(() => { el('shTorch').setAttribute('aria-pressed', String(on)); st.darkTicks = 0; st.darkOn = false; setNote(noteText(false)); })
      .catch(() => toast('ライトをつけられませんでした'));
  });
  // 画面をタップしたところにピントを合わせる（できる機種だけ）
  el('shOverlay').addEventListener('pointerdown', e => {
    if (!st.track || !st.caps.focusMode) return;
    const r = el('shOverlay').getBoundingClientRect();
    const fx = Math.min(1, Math.max(0, (e.clientX - r.left) / r.width)), fy = Math.min(1, Math.max(0, (e.clientY - r.top) / r.height));
    st.focus = { x: fx, y: fy, t: now() };
    const set = { pointsOfInterest: [{ x: fx, y: fy }] };
    if (st.caps.focusMode.includes('continuous')) set.focusMode = 'continuous';
    else if (st.caps.focusMode.includes('single-shot')) set.focusMode = 'single-shot';
    st.track.applyConstraints({ advanced: [set] }).catch(() => {});
    st.steadySince = 0; st.widths = []; // 新しいピントを待ってから撮る
  });

  return { open, close, isOpen: () => !el('shoot').hidden };
})();
