'use strict';
// =========================================================
// QuickTime（.mov）の、ブラウザでも Mediabunny でも読めない形式を読み書きする部品（自作。画面に依存しないので Node でもテストできる）
//   読む：PNG（png ）・アニメーション（rle ）・非圧縮（raw ）・フォト JPEG（jpeg）の動画。透明（アルファ）つきも
//     const mov = await QtMov.open(blob)
//       → mov.video = { codec, fourcc, width, height, depth, alpha, rotation, samples: [{ off, size, t, d, key }], duration }（なければ null）
//       → mov.otherVideo（ほかの形式の動画の fourcc。Mediabunny に任せる）・mov.duration
//     const dec = QtMov.decoder(mov.video, blob)
//       → await dec.frame(i) → { image: Blob }（PNG・JPEG。createImageBitmap で開く）か { rgba, width, height }（アニメーション・非圧縮）
//   書く：PNG の動画（透明つき）＋ 音（16 ビット PCM、リトルエンディアン 'sowt'）
//     const w = new QtMov.Writer(sink, { width, height, fps: [分子, 分母], audio: { rate, channels } | null })
//     await w.start(); await w.addFrame(png のバイト); await w.addAudio(Int16Array 左右交互); const blob = await w.finish()
//     sink は { write(u8), writeAt(位置, u8), finish() → Blob }（ByteSink）
// =========================================================
const QtMov = (() => {
  const OWN = { 'png ': 'png', 'rle ': 'qtrle', 'raw ': 'raw', jpeg: 'jpeg' };
  const fourcc = (d, o) => String.fromCharCode(d.getUint8(o), d.getUint8(o + 1), d.getUint8(o + 2), d.getUint8(o + 3));
  const CONTAINERS = new Set(['moov', 'trak', 'mdia', 'minf', 'stbl', 'edts', 'dinf']);

  class MovError extends Error { constructor(msg, code) { super(msg); this.code = code; } }

  // 一番外側の箱を、頭だけ読んで並べる（mdat は大きいので中身は読まない）
  async function topBoxes(blob) {
    const out = [];
    for (let p = 0; p + 8 <= blob.size && out.length < 1000;) {
      const h = new DataView(await blob.slice(p, p + 16).arrayBuffer());
      let size = h.getUint32(0), head = 8;
      const type = fourcc(h, 4);
      if (size === 1) { if (h.byteLength < 16) break; size = h.getUint32(8) * 4294967296 + h.getUint32(12); head = 16; }
      else if (size === 0) size = blob.size - p;
      if (size < head || !/^[\x20-\x7e]{4}$/.test(type)) break;
      out.push({ type, off: p, size, head });
      p += size;
    }
    return out;
  }
  // 箱の中身を読む（moov の中は全部メモリに読む）
  function children(d, start, end) {
    const out = [];
    for (let p = start; p + 8 <= end;) {
      let size = d.getUint32(p), head = 8;
      const type = fourcc(d, p + 4);
      if (size === 1) { size = d.getUint32(p + 8) * 4294967296 + d.getUint32(p + 12); head = 16; }
      else if (size === 0) size = end - p;
      if (size < head || p + size > end) break;
      out.push({ type, off: p, size, head, body: p + head, end: p + size });
      p += size;
    }
    return out;
  }
  const find = (d, box, type) => children(d, box.body, box.end).find(b => b.type === type);

  function parseTrak(d, trak) {
    const tk = find(d, trak, 'tkhd'), mdia = find(d, trak, 'mdia');
    if (!mdia) return null;
    const mdhd = find(d, mdia, 'mdhd'), hdlr = find(d, mdia, 'hdlr'), minf = find(d, mdia, 'minf');
    const stbl = minf && find(d, minf, 'stbl');
    if (!mdhd || !hdlr || !stbl) return null;
    const v1 = d.getUint8(mdhd.body) === 1;
    const timescale = d.getUint32(mdhd.body + (v1 ? 20 : 12)) || 1;
    const kind = fourcc(d, hdlr.body + 8);
    const stsd = find(d, stbl, 'stsd');
    if (!stsd || d.getUint32(stsd.body + 4) < 1) return { kind, fourcc: null };
    const e = stsd.body + 8, fc = fourcc(d, e + 4);
    const tr = { kind, fourcc: fc, timescale, stbl };
    if (kind === 'vide') {
      tr.width = d.getUint16(e + 32); tr.height = d.getUint16(e + 34); tr.depth = d.getUint16(e + 82);
      tr.rotation = 0;
      if (tk) {
        const tv1 = d.getUint8(tk.body) === 1, m = tk.body + (tv1 ? 52 : 40);
        const a = d.getInt32(m) / 65536, b = d.getInt32(m + 4) / 65536;
        const deg = Math.round(Math.atan2(b, a) * 180 / Math.PI);
        tr.rotation = ((Math.round(deg / 90) * 90) % 360 + 360) % 360;
      }
      // 使うのは最初の編集（elst）の始まりだけ（ほとんどの動画は 0）
      const edts = find(d, trak, 'edts'), elst = edts && find(d, edts, 'elst');
      tr.mediaStart = 0;
      if (elst && d.getUint32(elst.body + 4) >= 1) {
        const ev1 = d.getUint8(elst.body) === 1, q = elst.body + 8;
        const mt = ev1 ? Number(d.getBigInt64(q + 8)) : d.getInt32(q + 4);
        if (mt > 0) tr.mediaStart = mt;
      }
    }
    return tr;
  }

  // サンプル（1コマ）の場所・大きさ・時刻の表を作る
  function sampleTable(d, tr) {
    const st = tr.stbl, get = t => find(d, st, t);
    const stsz = get('stsz'), stsc = get('stsc'), stts = get('stts'), stco = get('stco'), co64 = get('co64'), stss = get('stss');
    if (!stsz || !stsc || !stts || !(stco || co64)) throw new MovError('動画の目次（サンプルの表）がありません', 'broken');
    const fixed = d.getUint32(stsz.body + 4), n = d.getUint32(stsz.body + 8);
    if (n > 2e6) throw new MovError('コマが多すぎます', 'broken');
    const sizes = new Array(n);
    for (let i = 0; i < n; i++) sizes[i] = fixed || d.getUint32(stsz.body + 12 + i * 4);
    const co = co64 || stco, nch = d.getUint32(co.body + 4), offs = new Array(nch);
    for (let i = 0; i < nch; i++) offs[i] = co64 ? d.getUint32(co.body + 8 + i * 8) * 4294967296 + d.getUint32(co.body + 12 + i * 8) : d.getUint32(co.body + 8 + i * 4);
    const nsc = d.getUint32(stsc.body + 4), runs = [];
    for (let i = 0; i < nsc; i++) runs.push({ first: d.getUint32(stsc.body + 8 + i * 12) - 1, per: d.getUint32(stsc.body + 12 + i * 12) });
    const samples = [];
    for (let r = 0, s = 0; r < runs.length && s < n; r++) {
      const endCh = r + 1 < runs.length ? runs[r + 1].first : nch;
      for (let c = runs[r].first; c < endCh && s < n; c++) {
        let off = offs[c];
        for (let k = 0; k < runs[r].per && s < n; k++, s++) { samples.push({ off, size: sizes[s] }); off += sizes[s]; }
      }
    }
    // 時刻（stts）
    let t = 0, s = 0;
    const nts = d.getUint32(stts.body + 4);
    for (let i = 0; i < nts && s < samples.length; i++) {
      const cnt = d.getUint32(stts.body + 8 + i * 8), dl = d.getUint32(stts.body + 12 + i * 8);
      for (let k = 0; k < cnt && s < samples.length; k++, s++) { samples[s].t = (t - (tr.mediaStart || 0)) / tr.timescale; samples[s].d = dl / tr.timescale; t += dl; }
    }
    for (; s < samples.length; s++) { samples[s].t = (t - (tr.mediaStart || 0)) / tr.timescale; samples[s].d = 0; }
    // 区切りのコマ（stss がなければ全部が区切り）
    if (stss) {
      const nk = d.getUint32(stss.body + 4);
      for (const x of samples) x.key = false;
      for (let i = 0; i < nk; i++) { const k = d.getUint32(stss.body + 8 + i * 4) - 1; if (samples[k]) samples[k].key = true; }
      if (samples[0]) samples[0].key = true;
    } else for (const x of samples) x.key = true;
    return samples.filter(x => x.size > 0 || x.d > 0);
  }

  async function open(blob) {
    const tops = await topBoxes(blob), moovBox = tops.find(b => b.type === 'moov');
    if (!moovBox) throw new MovError('QuickTime の目次（moov）が見つかりません', 'notmov');
    if (moovBox.size > 256 * 1048576) throw new MovError('目次が大きすぎます', 'broken');
    const d = new DataView(await blob.slice(moovBox.off, moovBox.off + moovBox.size).arrayBuffer());
    const moov = { body: moovBox.head, end: moovBox.size };
    if (find(d, moov, 'cmov')) throw new MovError('目次が圧縮された古い形式の MOV は読めません', 'unsupported');
    const res = { video: null, otherVideo: [], audio: 0, duration: 0 };
    const mvhd = find(d, moov, 'mvhd');
    if (mvhd) {
      const v1 = d.getUint8(mvhd.body) === 1, ts = d.getUint32(mvhd.body + (v1 ? 20 : 12));
      const dur = v1 ? d.getUint32(mvhd.body + 24) * 4294967296 + d.getUint32(mvhd.body + 28) : d.getUint32(mvhd.body + 16);
      if (ts) res.duration = dur / ts;
    }
    for (const trak of children(d, moov.body, moov.end).filter(b => b.type === 'trak')) {
      const tr = parseTrak(d, trak);
      if (!tr) continue;
      if (tr.kind === 'soun') { res.audio++; continue; }
      if (tr.kind !== 'vide' || !tr.fourcc) continue;
      if (!OWN[tr.fourcc]) { res.otherVideo.push(tr.fourcc); continue; }
      if (res.video) continue;
      const samples = sampleTable(d, tr);
      if (!samples.length) continue;
      const last = samples[samples.length - 1];
      res.video = {
        codec: OWN[tr.fourcc], fourcc: tr.fourcc, width: tr.width, height: tr.height, depth: tr.depth, rotation: tr.rotation,
        alpha: tr.depth === 32 && tr.fourcc !== 'jpeg', samples, duration: Math.max(0, last.t + (last.d || 0)),
      };
    }
    if (res.video) res.duration = Math.max(res.duration, res.video.duration);
    return res;
  }

  /* ---------- コマを開く ---------- */
  // アニメーション（QuickTime Animation、qtrle）：前のコマとの差だけが入っている。1・2・4・8 ビットは読まない
  function rleDecode(buf, w, h, depth, d) {
    if (d.length < 8) return false; // 変わらないコマ
    const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
    let p = 4, header = v.getUint16(p); p += 2;
    let start = 0, lines = h;
    if (header & 8) {
      if (d.length < 14) return false;
      start = v.getUint16(p); lines = v.getUint16(p + 4); p += 8;
      if (lines > h - start) return false;
    }
    const bpp = depth === 32 ? 4 : depth === 24 ? 3 : 2, n = d.length;
    for (let y = start; y < start + lines && p < n; y++) {
      let x = d[p++] - 1;
      while (p < n) {
        let code = d[p++];
        if (code > 127) code -= 256;
        if (code === -1) break;
        if (code === 0) { if (p >= n) return true; x += d[p++] - 1; }
        else if (code < 0) { // 同じ色がくり返す
          if (p + bpp > n) return true;
          for (let k = 0; k < -code; k++, x++) if (x >= 0 && x < w) putPx(buf, (y * w + x) * 4, d, p, bpp);
          p += bpp;
        } else { // 色がそのまま並ぶ
          for (let k = 0; k < code; k++, x++, p += bpp) if (x >= 0 && x < w && p + bpp <= n) putPx(buf, (y * w + x) * 4, d, p, bpp);
        }
      }
    }
    return true;
  }
  // 1画素：32 ビットは ARGB、24 ビットは RGB、16 ビットは RGB555（どれもビッグエンディアン）→ RGBA
  function putPx(buf, o, d, s, bpp) {
    if (bpp === 4) { buf[o + 3] = d[s]; buf[o] = d[s + 1]; buf[o + 1] = d[s + 2]; buf[o + 2] = d[s + 3]; }
    else if (bpp === 3) { buf[o] = d[s]; buf[o + 1] = d[s + 1]; buf[o + 2] = d[s + 2]; buf[o + 3] = 255; }
    else { const c = (d[s] << 8) | d[s + 1]; buf[o] = ((c >> 10) & 31) * 255 / 31 + 0.5 | 0; buf[o + 1] = ((c >> 5) & 31) * 255 / 31 + 0.5 | 0; buf[o + 2] = (c & 31) * 255 / 31 + 0.5 | 0; buf[o + 3] = 255; }
  }
  function rawDecode(buf, w, h, depth, d) {
    const bpp = depth === 32 ? 4 : depth === 24 ? 3 : 2, stride = Math.max(w * bpp, Math.floor(d.length / h));
    for (let y = 0; y < h; y++) {
      for (let x = 0, s = y * stride, o = y * w * 4; x < w && s + bpp <= d.length; x++, s += bpp, o += 4) putPx(buf, o, d, s, bpp);
    }
  }
  function decoder(video, blob) {
    const { codec, width: w, height: h, depth, samples } = video;
    if ((codec === 'qtrle' || codec === 'raw') && ![16, 24, 32].includes(depth)) throw new MovError(`この色数（${depth} ビット）の${codec === 'raw' ? '非圧縮' : 'アニメーション'}形式は読めません`, 'unsupported');
    const read = i => blob.slice(samples[i].off, samples[i].off + samples[i].size).arrayBuffer().then(b => new Uint8Array(b));
    if (codec === 'png' || codec === 'jpeg') {
      const type = codec === 'png' ? 'image/png' : 'image/jpeg';
      return { async frame(i) { return { image: new Blob([await read(i)], { type }) }; } };
    }
    const buf = new Uint8ClampedArray(w * h * 4);
    let last = -1, alphaChecked = false, ignoreAlpha = false;
    return {
      async frame(i) {
        if (codec === 'raw') rawDecode(buf, w, h, depth, await read(i));
        else {
          // 前のコマから順に足していく。戻るとき・遠くへ飛ぶときは、手前の区切りのコマから
          let from = last + 1;
          if (i < from || i - from > 300) {
            from = i; while (from > 0 && !samples[from].key) from--;
            buf.fill(0);
            if (depth !== 32) for (let k = 3; k < buf.length; k += 4) buf[k] = 255;
          }
          for (let k = from; k <= i; k++) rleDecode(buf, w, h, depth, await read(k));
        }
        last = i;
        // 32 ビットなのに透明度が全部 0 のもの（透明を使わずに書かれたもの）は、不透明として扱う
        if (depth === 32 && !alphaChecked) {
          alphaChecked = true; ignoreAlpha = true;
          for (let k = 3; k < buf.length; k += 4) if (buf[k]) { ignoreAlpha = false; break; }
        }
        let out = buf;
        if (ignoreAlpha) { out = new Uint8ClampedArray(buf); for (let k = 3; k < out.length; k += 4) out[k] = 255; }
        return { rgba: out, width: w, height: h };
      },
      get ignoreAlpha() { return ignoreAlpha; },
    };
  }

  /* ---------- 書く ---------- */
  const enc = s => Uint8Array.from(s, c => c.charCodeAt(0));
  function bytes(spec) { // [[種類, 値], …] → Uint8Array（ビッグエンディアン）
    let n = 0;
    for (const [t, v] of spec) n += t === 'u8' ? 1 : t === 'u16' || t === 'i16' ? 2 : t === 'u64' ? 8 : t === 'raw' ? v.length : 4;
    const out = new Uint8Array(n), dv = new DataView(out.buffer);
    let p = 0;
    for (const [t, v] of spec) {
      if (t === 'u8') dv.setUint8(p++, v);
      else if (t === 'u16') { dv.setUint16(p, v); p += 2; } else if (t === 'i16') { dv.setInt16(p, v); p += 2; }
      else if (t === 'u32') { dv.setUint32(p, v >>> 0); p += 4; } else if (t === 'i32') { dv.setInt32(p, v); p += 4; }
      else if (t === 'u64') { dv.setUint32(p, Math.floor(v / 4294967296)); dv.setUint32(p + 4, v >>> 0); p += 8; }
      else if (t === '4cc') { out.set(enc(v), p); p += 4; }
      else if (t === 'raw') { out.set(v, p); p += v.length; }
    }
    return out;
  }
  function box(type, ...parts) {
    let n = 8; for (const x of parts) n += x.length;
    const out = new Uint8Array(n), dv = new DataView(out.buffer);
    dv.setUint32(0, n); out.set(enc(type), 4);
    let p = 8; for (const x of parts) { out.set(x, p); p += x.length; }
    return out;
  }
  const MATRIX = [['u32', 0x10000], ['u32', 0], ['u32', 0], ['u32', 0], ['u32', 0x10000], ['u32', 0], ['u32', 0], ['u32', 0], ['u32', 0x40000000]];
  const pascal = (s, len) => { const b = new Uint8Array(len); const e = enc(s).slice(0, len - 1); b[0] = e.length; b.set(e, 1); return b; };
  const macTime = () => Math.floor(Date.now() / 1000) + 2082844800;

  class Writer {
    constructor(sink, { width, height, fps, audio = null }) {
      this.sink = sink; this.w = width; this.h = height;
      // 1コマの長さ = 分母 / 分子 秒。整数のコマ数（30 など）は 30000 / 1000 にする（細かい単位を好むソフトがあるため）
      const [num, den] = fps, k = den === 1 ? 1000 : 1;
      this.vScale = num * k; this.vDelta = den * k;
      this.audio = audio; this.pos = 0;
      this.frames = []; this.aChunks = []; this.aFrames = 0;
    }
    async start() {
      const ftyp = box('ftyp', bytes([['4cc', 'qt  '], ['u32', 0x200], ['4cc', 'qt  ']]));
      await this.sink.write(ftyp);
      this.mdatPos = ftyp.length;
      await this.sink.write(bytes([['u32', 1], ['4cc', 'mdat'], ['u64', 0]])); // 大きさはあとで書く（64 ビット）
      this.pos = this.mdatPos + 16;
    }
    async addFrame(data) {
      this.frames.push({ off: this.pos, size: data.length });
      await this.sink.write(data); this.pos += data.length;
    }
    // Int16Array（左右交互）。この端末の並び（リトルエンディアン）のまま 'sowt' として書く
    async addAudio(pcm) {
      if (!this.audio || !pcm.length) return;
      const b = new Uint8Array(pcm.buffer, pcm.byteOffset, pcm.byteLength), n = pcm.length / this.audio.channels;
      this.aChunks.push({ off: this.pos, frames: n }); this.aFrames += n;
      await this.sink.write(b.slice()); this.pos += b.length;
    }
    async finish() {
      await this.sink.writeAt(this.mdatPos + 8, bytes([['u64', this.pos - this.mdatPos]]));
      const moov = this.moov();
      await this.sink.write(moov); this.pos += moov.length;
      return this.sink.finish();
    }
    moov() {
      const now = macTime(), MS = 1000;
      const vDur = this.frames.length * this.vDelta, vSec = vDur / this.vScale;
      const aSec = this.audio ? this.aFrames / this.audio.rate : 0;
      const movieDur = Math.round(Math.max(vSec, aSec) * MS);
      const big = this.pos > 0xFFFFFFF0;
      const co = offs => big ? box('co64', bytes([['u32', 0], ['u32', offs.length], ...offs.map(o => ['u64', o])]))
        : box('stco', bytes([['u32', 0], ['u32', offs.length], ...offs.map(o => ['u32', o])]));
      const hdlr = (ct, st, name) => box('hdlr', bytes([['u32', 0], ['4cc', ct], ['4cc', st], ['u32', 0], ['u32', 0], ['u32', 0], ['raw', pascal(name, name.length + 1)]]));
      const dinf = box('dinf', box('dref', bytes([['u32', 0], ['u32', 1]]), box('alis', bytes([['u32', 1]]))));
      const tkhd = (id, dur, vol, w, h) => box('tkhd', bytes([['u32', 0x0F], ['u32', now], ['u32', now], ['u32', id], ['u32', 0], ['u32', dur], ['u32', 0], ['u32', 0],
        ['u16', 0], ['u16', 0], ['u16', vol], ['u16', 0], ...MATRIX, ['u32', w * 65536], ['u32', h * 65536]]));
      const mdhd = (scale, dur) => box('mdhd', bytes([['u32', 0], ['u32', now], ['u32', now], ['u32', scale], ['u32', dur], ['u16', 0], ['u16', 0]]));
      const traks = [];
      let id = 1;
      // 動画（PNG。32 ビット＝透明つき）
      {
        const n = this.frames.length;
        const stsd = box('stsd', bytes([['u32', 0], ['u32', 1]]), box('png ', bytes([['u32', 0], ['u16', 0], ['u16', 1],
          ['u16', 0], ['u16', 0], ['4cc', 'FFMP'], ['u32', 0], ['u32', 0x200], ['u16', this.w], ['u16', this.h],
          ['u32', 72 * 65536], ['u32', 72 * 65536], ['u32', 0], ['u16', 1], ['raw', pascal('PNG', 32)], ['u16', 32], ['i16', -1]])));
        const stbl = box('stbl', stsd,
          box('stts', bytes([['u32', 0], ['u32', 1], ['u32', n], ['u32', this.vDelta]])),
          box('stsc', bytes([['u32', 0], ['u32', 1], ['u32', 1], ['u32', 1], ['u32', 1]])),
          box('stsz', bytes([['u32', 0], ['u32', 0], ['u32', n], ...this.frames.map(f => ['u32', f.size])])),
          co(this.frames.map(f => f.off)));
        const minf = box('minf', box('vmhd', bytes([['u32', 1], ['u16', 0x40], ['u16', 0x8000], ['u16', 0x8000], ['u16', 0x8000]])),
          hdlr('dhlr', 'alis', 'DataHandler'), dinf, stbl);
        traks.push(box('trak', tkhd(id++, Math.round(vSec * MS), 0, this.w, this.h),
          box('mdia', mdhd(this.vScale, vDur), hdlr('mhlr', 'vide', 'VideoHandler'), minf)));
      }
      // 音（16 ビット PCM）。1サンプル＝左右ひと組
      if (this.audio && this.aChunks.length) {
        const { rate, channels } = this.audio;
        const stsd = box('stsd', bytes([['u32', 0], ['u32', 1]]), box('sowt', bytes([['u32', 0], ['u16', 0], ['u16', 1],
          ['u16', 0], ['u16', 0], ['u32', 0], ['u16', channels], ['u16', 16], ['u16', 0], ['u16', 0], ['u32', rate * 65536]])));
        // 同じ数のサンプルが続く塊はまとめる（stsc）
        const runs = [];
        this.aChunks.forEach((c, i) => { if (!runs.length || runs[runs.length - 1].per !== c.frames) runs.push({ first: i + 1, per: c.frames }); });
        const stbl = box('stbl', stsd,
          box('stts', bytes([['u32', 0], ['u32', 1], ['u32', this.aFrames], ['u32', 1]])),
          box('stsc', bytes([['u32', 0], ['u32', runs.length], ...runs.flatMap(r => [['u32', r.first], ['u32', r.per], ['u32', 1]])])),
          box('stsz', bytes([['u32', 0], ['u32', channels * 2], ['u32', this.aFrames]])),
          co(this.aChunks.map(c => c.off)));
        const minf = box('minf', box('smhd', bytes([['u32', 0], ['u16', 0], ['u16', 0]])), hdlr('dhlr', 'alis', 'DataHandler'), dinf, stbl);
        traks.push(box('trak', tkhd(id++, Math.round(aSec * MS), 0x100, 0, 0),
          box('mdia', mdhd(rate, this.aFrames), hdlr('mhlr', 'soun', 'SoundHandler'), minf)));
      }
      const mvhd = box('mvhd', bytes([['u32', 0], ['u32', now], ['u32', now], ['u32', MS], ['u32', movieDur], ['u32', 0x10000], ['u16', 0x100],
        ['u16', 0], ['u32', 0], ['u32', 0], ...MATRIX, ['u32', 0], ['u32', 0], ['u32', 0], ['u32', 0], ['u32', 0], ['u32', 0], ['u32', id]]));
      return box('moov', mvhd, ...traks);
    }
  }

  return { open, decoder, Writer, MovError, OWN };
})();
if (typeof module !== 'undefined') module.exports = QtMov;
