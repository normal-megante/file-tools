'use strict';
// =========================================================
// QR コードに小さな画像・短い声を入れる（このツール箱だけの形）
//
// QR の中身（バイトモードのバイト列）：
//   'F' 'T' 版(1) 種類 …
//   画像 'I'：形式（1 = WebP、2 = JPEG）、画像のデータ
//   声   'V'：形式（1 = Opus）、録音の速さ（kHz）、1 つの長さ（ms）、数 n（2 バイト）、
//            n 個の長さ（128 未満は 1 バイト、ほかは 2 バイト）、データ
// ふつうの QR 読み取りアプリでは、意味のない文字に見える。
//
//   QRMedia.parse(bytes)            … { type: 'image', mime, data } / { type: 'voice', rate, frameMs, packets } / { type: 'newer' } / null
//   QRMedia.fitImage(src, budget)   … 決めたバイト数に入る、いちばんきれいな画像（ブラウザだけ）
//   QRMedia.prepareAudio(blob)      … 声を 16kHz・モノラルにして、前後の無音を切り、音量をそろえる
//   QRMedia.encodeVoice(a, bps, budget) … Opus にして、入るだけ入れる（WebCodecs）
//   QRMedia.decodeVoice(parsed)     … { samples, rate }（WebCodecs）
//   QRMedia.wav(samples, rate)      … WAV の Blob
// =========================================================
const QRMedia = (() => {
  const VERSION = 1;
  const IMAGE = 0x49, VOICE = 0x56; // 'I' 'V'
  const MIME = { 1: 'image/webp', 2: 'image/jpeg' };
  const VOICE_HEAD = 9;

  // ふつうの読み取り機能（BarcodeDetector など）が文字にしたときの頭（版 1〜15）
  const looksLike = text => /^FT[\x01-\x0f][A-Z]/.test(text || '');

  function packImage(mime, data) {
    const code = +Object.keys(MIME).find(k => MIME[k] === mime);
    const out = new Uint8Array(5 + data.length);
    out.set([0x46, 0x54, VERSION, IMAGE, code]);
    out.set(data, 5);
    return out;
  }
  const lenBytes = n => (n < 128 ? 1 : 2);
  function packVoice(rate, frameMs, packets) {
    const head = [0x46, 0x54, VERSION, VOICE, 1, Math.round(rate / 1000), frameMs, packets.length >> 8, packets.length & 255];
    for (const p of packets) {
      if (p.length < 128) head.push(p.length); else head.push(0x80 | (p.length >> 8), p.length & 255);
    }
    const out = new Uint8Array(head.length + packets.reduce((a, p) => a + p.length, 0));
    out.set(head);
    let k = head.length;
    for (const p of packets) { out.set(p, k); k += p.length; }
    return out;
  }

  function parse(b) {
    if (!b || b.length < 5 || b[0] !== 0x46 || b[1] !== 0x54 || b[2] < 1 || b[2] > 15 || b[3] < 0x41 || b[3] > 0x5A) return null;
    if (b[2] > VERSION) return { type: 'newer' };
    if (b[3] === IMAGE) {
      const mime = MIME[b[4]];
      return mime ? { type: 'image', mime, data: b.slice(5) } : { type: 'broken' };
    }
    if (b[3] === VOICE) {
      if (b.length < VOICE_HEAD || b[4] !== 1) return { type: 'broken' };
      const rate = b[5] * 1000, frameMs = b[6], n = (b[7] << 8) | b[8], lens = [];
      let p = VOICE_HEAD;
      for (let i = 0; i < n; i++) {
        if (p >= b.length) return { type: 'broken' };
        let v = b[p++];
        if (v & 0x80) v = ((v & 0x7F) << 8) | b[p++];
        lens.push(v);
      }
      const packets = [];
      for (const l of lens) {
        if (p + l > b.length) return { type: 'broken' };
        packets.push(b.slice(p, p + l)); p += l;
      }
      if (!rate || !frameMs) return { type: 'broken' };
      return { type: 'voice', rate, frameMs, packets, seconds: n * frameMs / 1000 };
    }
    return { type: 'newer' };
  }

  /* ---------- 画像（ブラウザだけ） ---------- */
  const QUALITIES = [0.15, 0.3, 0.5, 0.7, 0.9];
  // Chrome の WebP には色の情報（ICCP、約 460 バイト）がつく。小さな画像ではそれが半分以上になるので、
  // 絵のデータ（VP8 / VP8L）だけの WebP にする（色は sRGB とみなされるので、見た目は同じ）
  function slimWebp(d) {
    const u32 = p => (d[p] | d[p + 1] << 8 | d[p + 2] << 16 | d[p + 3] << 24) >>> 0, id = p => String.fromCharCode(d[p], d[p + 1], d[p + 2], d[p + 3]);
    if (d.length < 20 || id(0) !== 'RIFF' || id(8) !== 'WEBP') return d;
    let p = 12, img = null;
    while (p + 8 <= d.length) {
      const name = id(p), len = u32(p + 4);
      if (name === 'ALPH' || name === 'ANIM') return d; // 透明・動くものはそのまま
      if (name === 'VP8 ' || name === 'VP8L') img = d.subarray(p, p + 8 + len + (len & 1));
      p += 8 + len + (len & 1);
    }
    if (!img) return d;
    const out = new Uint8Array(12 + img.length);
    out.set(d.subarray(0, 12)); out.set(img, 12);
    const size = out.length - 8;
    out[4] = size & 255; out[5] = size >> 8 & 255; out[6] = size >> 16 & 255; out[7] = size >>> 24;
    return out;
  }
  // 明るさだけにする（白黒）
  function toGrayCanvas(c) {
    const x = c.getContext('2d', { willReadFrequently: true }), d = x.getImageData(0, 0, c.width, c.height), p = d.data;
    for (let i = 0; i < p.length; i += 4) { const y = Math.round(0.299 * p[i] + 0.587 * p[i + 1] + 0.114 * p[i + 2]); p[i] = p[i + 1] = p[i + 2] = y; }
    x.putImageData(d, 0, 0);
    return c;
  }
  // 比べるための明るさの配列（ref の大きさにして）
  function lumaOf(img, w, h) {
    const c = newCanvas(w, h), x = c.getContext('2d', { willReadFrequently: true });
    x.fillStyle = '#fff'; x.fillRect(0, 0, w, h);
    x.imageSmoothingQuality = 'high'; x.drawImage(img, 0, 0, w, h);
    const p = x.getImageData(0, 0, w, h).data, out = new Float32Array(w * h);
    for (let i = 0, j = 0; j < out.length; i += 4, j++) out[j] = 0.299 * p[i] + 0.587 * p[i + 1] + 0.114 * p[i + 2];
    c.width = c.height = 0;
    return out;
  }
  // src（canvas か ImageBitmap）を budget バイト（頭の 5 バイトこみ）に入る画像にする。
  // 画質 5 段階それぞれで入るいちばん大きな大きさを探し、元の絵といちばん近く見えるものを選ぶ
  async function fitImage(src, budget, { gray = false } = {}) {
    const max = budget - 5;
    const type = canEncode('image/webp') ? 'image/webp' : 'image/jpeg';
    const long = Math.max(src.width, src.height), s0 = Math.min(1, 512 / long);
    let base = downscale(src, Math.max(1, Math.round(src.width * s0)), Math.max(1, Math.round(src.height * s0)), '#fff');
    if (gray) toGrayCanvas(base);
    const L0 = Math.max(base.width, base.height);
    const sizeFor = L => {
      const k = L / L0;
      return [Math.max(1, Math.round(base.width * k)), Math.max(1, Math.round(base.height * k))];
    };
    const cache = new Map();
    const scaled = L => { if (!cache.has(L)) { const [w, h] = sizeFor(L); cache.set(L, downscale(base, w, h, '#fff')); } return cache.get(L); };
    const enc = (L, q) => { const d = encodeCanvas(scaled(L), type, q); return type === 'image/webp' ? slimWebp(d) : d; };
    const cands = [];
    for (const q of QUALITIES) {
      let lo = 8, hi = L0, best = null;
      const first = enc(lo, q);
      if (first.length > max) continue;
      best = { L: lo, data: first };
      while (lo < hi) {
        const mid = Math.ceil((lo + hi) / 2), d = enc(mid, q);
        if (d.length <= max) { lo = mid; best = { L: mid, data: d }; } else hi = mid - 1;
      }
      cands.push({ q, ...best });
    }
    for (const c of cache.values()) c.width = c.height = 0;
    if (!cands.length) { base.width = base.height = 0; throw new Error('small'); }
    // 見比べる大きさ（長い辺 160）
    const rk = 160 / L0, rw = Math.max(1, Math.round(base.width * rk)), rh = Math.max(1, Math.round(base.height * rk));
    const ref = lumaOf(base, rw, rh);
    let pick = null;
    for (const c of cands) {
      const bmp = await createImageBitmap(new Blob([c.data], { type }));
      const got = lumaOf(bmp, rw, rh);
      c.w = bmp.width; c.h = bmp.height;
      bmp.close();
      let e = 0;
      for (let i = 0; i < ref.length; i++) { const d = ref[i] - got[i]; e += d * d; }
      c.err = e / ref.length;
      if (!pick || c.err < pick.err) pick = c;
    }
    base.width = base.height = 0; base = null;
    return { bytes: packImage(type, pick.data), mime: type, data: pick.data, w: pick.w, h: pick.h, quality: pick.q };
  }

  /* ---------- 声（ブラウザだけ） ---------- */
  const RATE = 16000, FRAME_MS = 60;
  const canEncodeVoice = async () => {
    try { return typeof AudioEncoder !== 'undefined' && (await AudioEncoder.isConfigSupported(encConfig(6000))).supported; } catch (e) { return false; }
  };
  const canDecodeVoice = () => typeof AudioDecoder !== 'undefined';
  const encConfig = bps => ({ codec: 'opus', sampleRate: RATE, numberOfChannels: 1, bitrate: bps, opus: { frameDuration: FRAME_MS * 1000, application: 'voip', signal: 'voice', complexity: 10 } });

  // 録音・音声ファイル → 16kHz・モノラル。低いうなり（100Hz より下）を切り、前後の無音を切り、音量をそろえる。
  // 返り値 { pcm, rate, seconds（切ったあと）, quiet（声が見つからない） }
  async function prepareAudio(blob, { maxSeconds = 10 } = {}) {
    const ctx = new OfflineAudioContext(1, 1, RATE);
    const buf = await ctx.decodeAudioData(await blob.arrayBuffer()); // この速さに直して読む
    const n = buf.length, ch = buf.numberOfChannels, mono = new Float32Array(n);
    for (let c = 0; c < ch; c++) { const d = buf.getChannelData(c); for (let i = 0; i < n; i++) mono[i] += d[i] / ch; }
    // 2 次の高域通過（100Hz）
    const w0 = 2 * Math.PI * 100 / RATE, al = Math.sin(w0) / (2 * Math.SQRT1_2), cs = Math.cos(w0), a0 = 1 + al;
    const b0 = (1 + cs) / 2 / a0, b1 = -(1 + cs) / a0, b2 = b0, a1 = -2 * cs / a0, a2 = (1 - al) / a0;
    let x1 = 0, x2 = 0, y1 = 0, y2 = 0;
    for (let i = 0; i < n; i++) {
      const x = mono[i], y = b0 * x + b1 * x1 + b2 * x2 - a1 * y1 - a2 * y2;
      x2 = x1; x1 = x; y2 = y1; y1 = y; mono[i] = y;
    }
    // 20ms ごとの音の大きさで、声のある所を探す
    const win = RATE / 50, nw = Math.floor(n / win), rms = new Float32Array(nw);
    let top = 0;
    for (let k = 0; k < nw; k++) {
      let s = 0;
      for (let i = k * win; i < (k + 1) * win; i++) s += mono[i] * mono[i];
      rms[k] = Math.sqrt(s / win); top = Math.max(top, rms[k]);
    }
    const thr = Math.max(top * 0.08, 0.004);
    let first = -1, last = -1;
    for (let k = 0; k < nw; k++) if (rms[k] >= thr) { if (first < 0) first = k; last = k; }
    if (first < 0 || top < 0.003) return { pcm: new Float32Array(0), rate: RATE, seconds: 0, quiet: true };
    const start = Math.max(0, first * win - RATE * 0.1), end = Math.min(n, (last + 1) * win + RATE * 0.15, start + RATE * maxSeconds);
    const pcm = mono.slice(start, end);
    let peak = 0;
    for (const v of pcm) peak = Math.max(peak, Math.abs(v));
    const gain = Math.min(0.89 / (peak || 1), 10);
    for (let i = 0; i < pcm.length; i++) pcm[i] *= gain;
    fade(pcm, RATE * 0.01);
    return { pcm, rate: RATE, seconds: pcm.length / RATE, tooLong: (last + 1) * win > start + RATE * maxSeconds, quiet: false };
  }
  function fade(pcm, len) {
    len = Math.min(len, pcm.length / 2);
    for (let i = 0; i < len; i++) { const g = i / len; pcm[i] *= g; pcm[pcm.length - 1 - i] *= g; }
  }

  async function opusPackets(pcm, bps) {
    const out = [];
    let err = null;
    const e = new AudioEncoder({ output: c => { const b = new Uint8Array(c.byteLength); c.copyTo(b); out.push(b); }, error: x => { err = x; } });
    e.configure(encConfig(bps));
    e.encode(new AudioData({ format: 'f32', sampleRate: RATE, numberOfFrames: pcm.length, numberOfChannels: 1, timestamp: 0, data: pcm }));
    await e.flush();
    e.close();
    if (err) throw err;
    return out;
  }
  const sizeOf = packets => VOICE_HEAD + packets.reduce((a, p) => a + p.length + lenBytes(p.length), 0);
  // 入るだけの長さにする。はみ出す分は、声を短く切って（終わりを少し弱めて）作り直す
  async function encodeVoice(a, bps, budget) {
    let packets = await opusPackets(a.pcm, bps), pcm = a.pcm;
    for (let round = 0; round < 4 && sizeOf(packets) > budget; round++) {
      let size = VOICE_HEAD, keep = 0;
      for (const p of packets) { const add = p.length + lenBytes(p.length); if (size + add > budget) break; size += add; keep++; }
      // 少し余裕をとって切る（作り直すと、1 つずつの大きさが少し変わる）
      const len = Math.max(0, Math.floor((keep - 1 - round) * FRAME_MS / 1000 * RATE));
      pcm = a.pcm.slice(0, len);
      fade(pcm, RATE * 0.06);
      packets = len ? await opusPackets(pcm, bps) : [];
    }
    while (packets.length && sizeOf(packets) > budget) packets.pop();
    return { bytes: packVoice(RATE, FRAME_MS, packets), seconds: Math.min(pcm.length / RATE, packets.length * FRAME_MS / 1000), full: a.seconds };
  }

  async function decodeVoice(v) {
    const chunks = [];
    let err = null, rate = 48000;
    const d = new AudioDecoder({
      output: a => { const f = new Float32Array(a.numberOfFrames); a.copyTo(f, { planeIndex: 0, format: 'f32-planar' }); rate = a.sampleRate; chunks.push(f); a.close(); },
      error: x => { err = x; },
    });
    d.configure({ codec: 'opus', sampleRate: 48000, numberOfChannels: 1 });
    v.packets.forEach((p, i) => d.decode(new EncodedAudioChunk({ type: 'key', timestamp: i * v.frameMs * 1000, data: p })));
    await d.flush();
    d.close();
    if (err) throw err;
    const samples = new Float32Array(chunks.reduce((a, c) => a + c.length, 0));
    let k = 0;
    for (const c of chunks) { samples.set(c, k); k += c.length; }
    return { samples, rate };
  }

  // 16 ビットの WAV（どの端末でも再生できる）
  function wav(samples, rate) {
    const n = samples.length, buf = new ArrayBuffer(44 + n * 2), v = new DataView(buf);
    const str = (o, s) => { for (let i = 0; i < s.length; i++) v.setUint8(o + i, s.charCodeAt(i)); };
    str(0, 'RIFF'); v.setUint32(4, 36 + n * 2, true); str(8, 'WAVE'); str(12, 'fmt ');
    v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true); v.setUint32(24, rate, true);
    v.setUint32(28, rate * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true); str(36, 'data'); v.setUint32(40, n * 2, true);
    for (let i = 0; i < n; i++) v.setInt16(44 + i * 2, Math.max(-1, Math.min(1, samples[i])) * 32767, true);
    return new Blob([buf], { type: 'audio/wav' });
  }

  return { parse, looksLike, packImage, packVoice, fitImage, prepareAudio, encodeVoice, decodeVoice, wav, canEncodeVoice, canDecodeVoice, VOICE_HEAD };
})();

if (typeof module === 'object' && module.exports) module.exports = QRMedia; // テスト用
