(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.PhotoEditorDigicam = api;
})(globalThis, function () {
  'use strict';

  // Heisei digicam look, ported from the noooma web tool (apps/heisei-digicam).
  // The filter, presets, seven-segment date and grain streams follow that tool;
  // only the JPEG wear is done here with an in-memory DCT round trip so the whole
  // stage stays synchronous on both the main renderer and the worker.
  // Pixels inside the filter are RGB floats, 0-1. Runs in Node, workers and pages.

  const STRENGTH_MIN = 0;
  const STRENGTH_MAX = 150;
  const STRENGTH_DEFAULT = 100;
  const DATE_FORMATS = Object.freeze(['yy', 'ymd', 'ymdhm']);
  const DATE_FORMAT_DEFAULT = 'yy';
  const MAX_WORK_PIXELS = 4000000;

  const NEUTRAL = Object.freeze({
    exp: 1, wb: [1, 1, 1], con: 1, sat: 1, lift: [0, 0, 0], gain: 1, flash: 0, falloff: 0, vig: 0,
    noise: 0, chroma: 0, sharp: 0, soft: 0, shake: 0, smear: 0, nr: 0, jpeg: 0.95, hue: [],
  });

  // Values come from the approved web tool. hue: [center deg, width deg, sat x, shift deg, value +-].
  const PRESETS = Object.freeze([
    { id: 'flash', group: 'scene', res: 1200,
      p: { exp: 0.97, wb: [0.96, 1.0, 1.1], con: 1.2, sat: 1.05, lift: [0, 0.005, 0.02], gain: 1, flash: 0.6, falloff: 0.6, vig: 0.35, noise: 0.045, chroma: 0.035, sharp: 0.7, soft: 0.6, smear: 0.07, jpeg: 0.72 } },
    { id: 'y2016', group: 'scene', res: 1080,
      p: { exp: 1.04, wb: [1.05, 0.97, 1.0], con: 0.88, sat: 0.7, lift: [0.11, 0.065, 0.09], gain: 0.95, vig: 0.12, noise: 0.018, chroma: 0.006, soft: 0.4, jpeg: 0.86 } },
    { id: 'ccd', group: 'scene', res: 1200,
      p: { exp: 1.14, wb: [0.98, 1.02, 1.07], con: 1.14, sat: 1.28, lift: [0, 0, 0.01], gain: 1, vig: 0.18, noise: 0.022, chroma: 0.018, sharp: 1.1, soft: 0.5, smear: 0.05, jpeg: 0.7 } },
    { id: 'vga', group: 'scene', res: 480,
      p: { exp: 1.06, wb: [1.03, 1.06, 0.88], con: 1.1, sat: 0.85, lift: [0.02, 0.025, 0], gain: 0.98, vig: 0.32, noise: 0.05, chroma: 0.05, sharp: 0.55, soft: 0.8, jpeg: 0.42 } },
    { id: 'indoor', group: 'scene', res: 1200,
      p: { exp: 0.95, wb: [1.13, 1.0, 0.78], con: 1.1, sat: 1.0, lift: [0.02, 0.01, 0], gain: 1, vig: 0.3, noise: 0.075, chroma: 0.06, sharp: 0.5, soft: 0.6, shake: 2.2, jpeg: 0.7 } },
    { id: 'green', group: 'color', res: 1200,
      p: { exp: 1.03, wb: [0.98, 1.0, 1.03], con: 1.1, sat: 1.1, lift: [0, 0, 0.005], gain: 1, vig: 0.15, noise: 0.018, chroma: 0.01, sharp: 0.5, soft: 0.4, nr: 0.25, jpeg: 0.82,
        hue: [[115, 50, 1.4, 8, -0.03], [205, 40, 1.3, -6, -0.04], [20, 25, 1.05, -4, 0]] } },
    { id: 'gold', group: 'color', res: 1200,
      p: { exp: 1.04, wb: [1.08, 1.03, 0.86], con: 1.12, sat: 1.15, lift: [0.025, 0.018, 0], gain: 0.97, vig: 0.22, noise: 0.03, chroma: 0.02, sharp: 0.6, soft: 0.6, jpeg: 0.75,
        hue: [[55, 30, 1.3, -4, 0.02], [5, 25, 1.2, 4, 0]] } },
    { id: 'skin', group: 'color', res: 1200,
      p: { exp: 1.09, wb: [1.03, 1.0, 0.97], con: 1.04, sat: 1.06, lift: [0.01, 0.005, 0.005], gain: 1, vig: 0.1, noise: 0.02, chroma: 0.008, sharp: 0.4, soft: 0.5, nr: 0.55, jpeg: 0.85,
        hue: [[22, 25, 0.92, 2, 0.04], [355, 20, 1.18, 0, 0]] } },
    { id: 'cool', group: 'color', res: 1200,
      p: { exp: 1.03, wb: [0.94, 1.0, 1.09], con: 1.2, sat: 1.12, lift: [0, 0.005, 0.015], gain: 1, vig: 0.18, noise: 0.028, chroma: 0.02, sharp: 1.25, soft: 0.4, jpeg: 0.75,
        hue: [[220, 40, 1.2, 0, 0], [185, 30, 1.2, 4, 0]] } },
    { id: 'sky', group: 'color', res: 1200,
      p: { exp: 1.02, wb: [0.99, 1.0, 1.02], con: 1.08, sat: 1.06, lift: [0, 0, 0], gain: 1, vig: 0.12, noise: 0.02, chroma: 0.01, sharp: 0.6, soft: 0.4, jpeg: 0.8,
        hue: [[225, 45, 1.45, 6, -0.14], [195, 25, 1.25, 12, -0.06]] } },
    { id: 'paint', group: 'color', res: 1200,
      p: { exp: 0.98, wb: [1.0, 1.0, 1.02], con: 1.12, sat: 1.1, lift: [0.01, 0.01, 0.01], gain: 1, vig: 0.22, noise: 0.06, chroma: 0.05, sharp: 0.9, soft: 0.3, nr: 1.0, jpeg: 0.72 } },
  ].map((preset) => Object.freeze(preset)));

  const PRESET_IDS = Object.freeze(PRESETS.map((preset) => preset.id));

  function presetById(id) {
    return PRESETS.find((preset) => preset.id === id) || null;
  }

  function clampNumber(value, min, max, fallback) {
    const numericValue = Number(value);
    return Number.isFinite(numericValue) ? Math.max(min, Math.min(max, numericValue)) : fallback;
  }

  function getDefaultState() {
    return { preset: '', strength: STRENGTH_DEFAULT, dateOn: true, dateFormat: DATE_FORMAT_DEFAULT };
  }

  function normalizeState(raw) {
    const defaults = getDefaultState();
    if (!raw || typeof raw !== 'object') return defaults;
    return {
      preset: PRESET_IDS.includes(raw.preset) ? raw.preset : '',
      strength: Math.round(clampNumber(raw.strength, STRENGTH_MIN, STRENGTH_MAX, defaults.strength)),
      dateOn: typeof raw.dateOn === 'boolean' ? raw.dateOn : defaults.dateOn,
      dateFormat: DATE_FORMATS.includes(raw.dateFormat) ? raw.dateFormat : defaults.dateFormat,
    };
  }

  function isActive(state) {
    const normalized = normalizeState(state);
    return Boolean(normalized.preset) && normalized.strength > 0;
  }

  // Strength s (0-1.5) moves every value from NEUTRAL toward (and past) the preset.
  function mix(params, s) {
    const lerp = (a, b) => a + (b - a) * s;
    const lerp3 = (a, b) => (b ? [lerp(a[0], b[0]), lerp(a[1], b[1]), lerp(a[2], b[2])] : a.slice());
    const num = (key) => lerp(NEUTRAL[key], params[key] ?? NEUTRAL[key]);
    const jpegTarget = params.jpeg ?? NEUTRAL.jpeg;
    return {
      exp: num('exp'), wb: lerp3(NEUTRAL.wb, params.wb), con: num('con'), sat: num('sat'),
      lift: lerp3(NEUTRAL.lift, params.lift), gain: num('gain'),
      flash: num('flash'), falloff: num('falloff'), vig: num('vig'), noise: num('noise'),
      chroma: num('chroma'), sharp: num('sharp'), soft: num('soft'), shake: num('shake'),
      smear: num('smear'), nr: num('nr'),
      jpeg: s <= 0 ? NEUTRAL.jpeg : Math.max(0.3, NEUTRAL.jpeg + (jpegTarget - NEUTRAL.jpeg) * Math.min(s, 1.5)),
      hue: (params.hue || []).map(([c, w, sat, sh, lum]) => [c, w, 1 + (sat - 1) * s, sh * s, lum * s]),
    };
  }

  // Deterministic randomness: the same photo gives the same grain every time.
  function fnv1a(text) {
    let h = 0x811c9dc5;
    const value = String(text);
    for (let i = 0; i < value.length; i++) {
      h ^= value.charCodeAt(i);
      h = Math.imul(h, 0x01000193);
    }
    return h >>> 0;
  }

  function mixSeed(seed, variant, presetId) {
    return fnv1a(`${seed >>> 0}:${variant}:${presetId}`);
  }

  function mulberry32(seed) {
    let a = seed | 0;
    return () => {
      a = (a + 0x6d2b79f5) | 0;
      let t = Math.imul(a ^ (a >>> 15), 1 | a);
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
      return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
    };
  }

  function gaussFactory(rnd) {
    let spare = null;
    return () => {
      if (spare !== null) {
        const s = spare;
        spare = null;
        return s;
      }
      let u;
      let v;
      let s;
      do {
        u = rnd() * 2 - 1;
        v = rnd() * 2 - 1;
        s = u * u + v * v;
      } while (s >= 1 || s === 0);
      const m = Math.sqrt((-2 * Math.log(s)) / s);
      spare = v * m;
      return u * m;
    };
  }

  function streams(seed) {
    return { shape: mulberry32(seed ^ 0x9e3779b9), grain: mulberry32(seed) };
  }

  // Gaussian blur on plain arrays (sigma < 2: true weights, otherwise three box passes).
  function kernel(sigma) {
    const r = Math.max(1, Math.ceil(sigma * 2.5));
    const k = new Float32Array(r * 2 + 1);
    let sum = 0;
    for (let i = -r; i <= r; i++) {
      const v = Math.exp(-(i * i) / (2 * sigma * sigma));
      k[i + r] = v;
      sum += v;
    }
    for (let i = 0; i < k.length; i++) k[i] /= sum;
    return k;
  }

  function convolveLine(src, dst, start, n, step, k) {
    const r = (k.length - 1) >> 1;
    for (let i = 0; i < n; i++) {
      let acc = 0;
      for (let j = -r; j <= r; j++) {
        const p = i + j < 0 ? 0 : i + j >= n ? n - 1 : i + j;
        acc += src[start + p * step] * k[j + r];
      }
      dst[start + i * step] = acc;
    }
  }

  function boxLine(src, dst, start, n, step, r) {
    const at = (i) => src[start + (i < 0 ? 0 : i >= n ? n - 1 : i) * step];
    const w = r * 2 + 1;
    let acc = 0;
    for (let j = -r; j <= r; j++) acc += at(j);
    for (let i = 0; i < n; i++) {
      dst[start + i * step] = acc / w;
      acc += at(i + r + 1) - at(i - r);
    }
  }

  function boxRadii(sigma) {
    const wIdeal = Math.sqrt((12 * sigma * sigma) / 3 + 1);
    let wl = Math.floor(wIdeal);
    if (wl % 2 === 0) wl--;
    const wu = wl + 2;
    const m = Math.round((12 * sigma * sigma - 3 * wl * wl - 12 * wl - 9) / (-4 * wl - 4));
    const r = (i) => ((i < m ? wl : wu) - 1) / 2;
    return [r(0), r(1), r(2)];
  }

  function gaussBlur(data, w, h, channels, sigma) {
    if (!(sigma > 0.05) || w < 1 || h < 1) return;
    const tmp = new Float32Array(data.length);
    if (sigma < 2) {
      const k = kernel(sigma);
      for (let c = 0; c < channels; c++) {
        for (let y = 0; y < h; y++) convolveLine(data, tmp, y * w * channels + c, w, channels, k);
        for (let x = 0; x < w; x++) convolveLine(tmp, data, x * channels + c, h, w * channels, k);
      }
      return;
    }
    for (const r of boxRadii(sigma)) {
      if (r < 1) continue;
      for (let c = 0; c < channels; c++) {
        for (let y = 0; y < h; y++) boxLine(data, tmp, y * w * channels + c, w, channels, r);
        for (let x = 0; x < w; x++) boxLine(tmp, data, x * channels + c, h, w * channels, r);
      }
    }
  }

  const clamp01 = (v) => (v < 0 ? 0 : v > 1 ? 1 : v);

  function clampAll(d) {
    for (let i = 0; i < d.length; i++) d[i] = clamp01(d[i]);
  }

  function sample(src, w, h, x, y, c) {
    const fx = Math.min(w - 1, Math.max(0, x));
    const fy = Math.min(h - 1, Math.max(0, y));
    const x0 = Math.floor(fx);
    const y0 = Math.floor(fy);
    const x1 = Math.min(w - 1, x0 + 1);
    const y1 = Math.min(h - 1, y0 + 1);
    const tx = fx - x0;
    const ty = fy - y0;
    const a = src[(y0 * w + x0) * 3 + c];
    const b = src[(y0 * w + x1) * 3 + c];
    const d = src[(y1 * w + x0) * 3 + c];
    const e = src[(y1 * w + x1) * 3 + c];
    return (a + (b - a) * tx) * (1 - ty) + (d + (e - d) * tx) * ty;
  }

  // Average of 7 shifted copies along one direction (camera shake).
  function shake(src, w, h, len, angle) {
    const offsets = [0, -1 / 3, -1 / 6, 0, 1 / 6, 1 / 3, 1 / 2];
    const out = new Float32Array(src.length);
    const cx = Math.cos(angle);
    const sy = Math.sin(angle);
    for (const o of offsets) {
      const dx = cx * o * len;
      const dy = sy * o * len;
      for (let y = 0; y < h; y++) {
        for (let x = 0; x < w; x++) {
          const i = (y * w + x) * 3;
          for (let c = 0; c < 3; c++) out[i + c] += sample(src, w, h, x - dx, y - dy, c);
        }
      }
    }
    for (let i = 0; i < out.length; i++) out[i] /= offsets.length;
    return out;
  }

  // Chroma noise: a field at 1/3 resolution, bilinearly enlarged (blotchy, like old sensors).
  function chromaField(w, h, g) {
    const cw = Math.max(2, Math.round(w / 3));
    const ch = Math.max(2, Math.round(h / 3));
    const small = new Float32Array(cw * ch * 3);
    for (let i = 0; i < cw * ch; i++) {
      small[i * 3] = g();
      small[i * 3 + 1] = g();
    }
    const out = new Float32Array(w * h * 2);
    const sx = cw / w;
    const syy = ch / h;
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const u = (x + 0.5) * sx - 0.5;
        const v = (y + 0.5) * syy - 0.5;
        const o = (y * w + x) * 2;
        out[o] = sample(small, cw, ch, u, v, 0);
        out[o + 1] = sample(small, cw, ch, u, v, 1);
      }
    }
    return out;
  }

  // The look itself. src is RGB (w x h x 3, 0-1) and is not modified.
  // options.full false: the quick colour-only version (used while dragging).
  function applyFilter(src, w, h, P, seed, options = {}) {
    const full = options.full !== false;
    const S = Math.min(w, h);
    const { shape, grain } = streams(seed);
    const g = gaussFactory(grain);
    const r1 = shape();
    const r2 = shape();
    const r3 = shape();
    const r4 = shape();
    const noiseScale = options.noiseScale ?? 1;
    let d = src.slice();

    // 1. Softness and shake.
    if (full) {
      if (P.soft > 0.01) gaussBlur(d, w, h, 3, (P.soft * S) / 1000);
      if (P.shake > 0.05) {
        const angle = r1 * 0.6 - 0.3 + (r2 < 0.5 ? 0 : (Math.PI / 2) * 0.3);
        d = shake(d, w, h, (P.shake * S) / 1000, angle);
      }
    }

    // 2. Per pixel.
    const fx = w * (0.5 + (r3 - 0.5) * 0.08);
    const fy = h * (0.42 + (r4 - 0.5) * 0.08);
    const sig2 = 2 * (S * 0.42) ** 2;
    const chroma = P.chroma * noiseScale > 0.0005 ? chromaField(w, h, g) : null;
    const noise = P.noise * noiseScale;
    const chromaAmt = P.chroma * noiseScale;
    const colClip = new Float32Array(w);
    const [wr, wg, wb] = P.wb;
    const [lr, lg, lb] = P.lift;
    const useFlash = P.flash > 0 || P.falloff > 0;
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const p = y * w + x;
        const i = p * 3;
        let r = d[i];
        let gg = d[i + 1];
        let b = d[i + 2];
        let e = P.exp;
        if (useFlash) {
          const dx = x - fx;
          const dy = y - fy;
          const q = Math.exp(-(dx * dx + dy * dy) / sig2);
          e *= 1 - P.falloff * (1 - q);
          const pw = 1 + P.flash * 1.5 * q;
          r = 1 - Math.pow(1 - Math.min(1, r), pw);
          gg = 1 - Math.pow(1 - Math.min(1, gg), pw);
          b = 1 - Math.pow(1 - Math.min(1, b), pw);
        }
        r *= e * wr;
        gg *= e * wg;
        b *= e * wb;
        r = 0.5 + (r - 0.5) * P.con;
        gg = 0.5 + (gg - 0.5) * P.con;
        b = 0.5 + (b - 0.5) * P.con;
        if (P.hue.length) {
          const mx = Math.max(r, gg, b);
          const mn = Math.min(r, gg, b);
          const dl = mx - mn;
          if (dl > 1e-4 && mx > 0) {
            let hh = mx === r ? ((gg - b) / dl) % 6 : mx === gg ? (b - r) / dl + 2 : (r - gg) / dl + 4;
            hh *= 60;
            if (hh < 0) hh += 360;
            let sv = dl / mx;
            let vv = mx;
            let ds = 0;
            let dh = 0;
            let dv = 0;
            for (const [c, bw, sat, sh, lum] of P.hue) {
              let dd = Math.abs(hh - c);
              if (dd > 180) dd = 360 - dd;
              if (dd >= bw) continue;
              const k = (0.5 + 0.5 * Math.cos((Math.PI * dd) / bw)) * Math.min(1, sv * 3);
              ds += (sat - 1) * k;
              dh += sh * k;
              dv += lum * k;
            }
            hh = (((hh + dh) % 360) + 360) % 360;
            sv = Math.min(1, Math.max(0, sv * (1 + ds)));
            vv *= 1 + dv;
            const C = vv * sv;
            const X = C * (1 - Math.abs(((hh / 60) % 2) - 1));
            const m0 = vv - C;
            const seg = Math.floor(hh / 60);
            if (seg === 0) { r = C; gg = X; b = 0; }
            else if (seg === 1) { r = X; gg = C; b = 0; }
            else if (seg === 2) { r = 0; gg = C; b = X; }
            else if (seg === 3) { r = 0; gg = X; b = C; }
            else if (seg === 4) { r = X; gg = 0; b = C; }
            else { r = C; gg = 0; b = X; }
            r += m0;
            gg += m0;
            b += m0;
          }
        }
        const L = 0.299 * r + 0.587 * gg + 0.114 * b;
        r = L + (r - L) * P.sat;
        gg = L + (gg - L) * P.sat;
        b = L + (b - L) * P.sat;
        if (P.vig > 0) {
          const vx = (x / w - 0.5) * 2;
          const vy = (y / h - 0.5) * 2;
          const v = 1 - P.vig * Math.pow((vx * vx + vy * vy) / 2, 1.2);
          r *= v;
          gg *= v;
          b *= v;
        }
        r = clamp01(r);
        gg = clamp01(gg);
        b = clamp01(b);
        r = lr + r * (P.gain - lr);
        gg = lg + gg * (P.gain - lg);
        b = lb + b * (P.gain - lb);
        const L2 = 0.299 * r + 0.587 * gg + 0.114 * b;
        const amt = 0.35 + 0.65 * (1 - L2);
        if (noise > 0) {
          const n = g() * noise * amt;
          r += n;
          gg += n;
          b += n;
        }
        if (chroma) {
          const cu = chroma[p * 2];
          const cv = chroma[p * 2 + 1];
          const ca = chromaAmt * amt;
          r += cv * ca;
          b += cu * ca;
          gg -= (cu + cv) * 0.3 * ca;
        }
        d[i] = clamp01(r);
        d[i + 1] = clamp01(gg);
        d[i + 2] = clamp01(b);
        if (L2 > 0.985) colClip[x] += 1;
      }
    }
    if (!full) return d;

    // 3. Vertical smear from blown highlights (CCD).
    if (P.smear > 0.005) {
      const sm = new Float32Array(w);
      for (let x = 0; x < w; x++) sm[x] = Math.min(1, colClip[x] / (h * 0.15)) * P.smear;
      const smooth = sm.slice();
      for (let x = 1; x < w - 1; x++) smooth[x] = (sm[x - 1] + sm[x] * 2 + sm[x + 1]) / 4;
      for (let x = 0; x < w; x++) {
        const a = smooth[x];
        if (a < 0.003) continue;
        for (let y = 0; y < h; y++) {
          const i = (y * w + x) * 3;
          d[i] = clamp01(d[i] + a * 0.85);
          d[i + 1] = clamp01(d[i + 1] + a * 0.85);
          d[i + 2] = clamp01(d[i + 2] + a * 0.9);
        }
      }
    }

    // 4. Noise reduction that smears flat areas (watercolour).
    if (P.nr > 0.01) {
      const bl = d.slice();
      gaussBlur(bl, w, h, 3, Math.max(1.2, S / 320));
      const thr = 0.035 + 0.07 * P.nr;
      const k = Math.min(1, P.nr);
      for (let i = 0; i < d.length; i += 3) {
        const df = (Math.abs(d[i] - bl[i]) + Math.abs(d[i + 1] - bl[i + 1]) + Math.abs(d[i + 2] - bl[i + 2])) / 3;
        const wgt = k * Math.exp(-(df / thr) * (df / thr));
        d[i] += (bl[i] - d[i]) * wgt;
        d[i + 1] += (bl[i + 1] - d[i + 1]) * wgt;
        d[i + 2] += (bl[i + 2] - d[i + 2]) * wgt;
      }
      clampAll(d);
    }

    // 5. Sharpening halo.
    if (P.sharp > 0.01) {
      const bl = d.slice();
      gaussBlur(bl, w, h, 3, Math.max(0.7, S / 900));
      for (let i = 0; i < d.length; i++) d[i] += (d[i] - bl[i]) * P.sharp;
      clampAll(d);
    }
    return d;
  }

  // RGBA bytes -> RGB floats. Alpha is kept by the caller, so colour is read as is.
  function toFloatRgb(rgba) {
    const n = rgba.length / 4;
    const out = new Float32Array(n * 3);
    for (let p = 0; p < n; p++) {
      out[p * 3] = rgba[p * 4] / 255;
      out[p * 3 + 1] = rgba[p * 4 + 1] / 255;
      out[p * 3 + 2] = rgba[p * 4 + 2] / 255;
    }
    return out;
  }

  // RGB floats -> RGBA bytes, alpha untouched.
  function writeFloatRgb(rgb, out) {
    const n = rgb.length / 3;
    for (let p = 0; p < n; p++) {
      out[p * 4] = rgb[p * 3] * 255 + 0.5;
      out[p * 4 + 1] = rgb[p * 3 + 1] * 255 + 0.5;
      out[p * 4 + 2] = rgb[p * 3 + 2] * 255 + 0.5;
    }
  }

  // JPEG wear: YCbCr, 4:2:0 chroma, 8x8 DCT quantised with the IJG tables at the given
  // quality (0-1, like canvas.toBlob), then decoded again. Works in place on RGBA bytes.
  const LUMA_TABLE = [
    16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55,
    14, 13, 16, 24, 40, 57, 69, 56, 14, 17, 22, 29, 51, 87, 80, 62,
    18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113, 92,
    49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99,
  ];
  const CHROMA_TABLE = [
    17, 18, 24, 47, 99, 99, 99, 99, 18, 21, 26, 66, 99, 99, 99, 99,
    24, 26, 56, 99, 99, 99, 99, 99, 47, 66, 99, 99, 99, 99, 99, 99,
    99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99,
    99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99,
  ];
  const DCT_COS = (() => {
    const table = new Float64Array(64);
    for (let u = 0; u < 8; u++) {
      const cu = u === 0 ? Math.SQRT1_2 : 1;
      for (let x = 0; x < 8; x++) table[u * 8 + x] = (cu / 2) * Math.cos(((2 * x + 1) * u * Math.PI) / 16);
    }
    return table;
  })();

  function quantTable(base, quality) {
    const q = Math.round(clampNumber(quality * 100, 1, 100, 92));
    const scale = q < 50 ? 5000 / q : 200 - q * 2;
    return base.map((value) => Math.max(1, Math.min(255, Math.floor((value * scale + 50) / 100))));
  }

  // Quantise one plane (w x h floats, level shifted) in 8x8 blocks, in place.
  function quantisePlane(plane, w, h, table) {
    const block = new Float64Array(64);
    const tmp = new Float64Array(64);
    for (let by = 0; by < h; by += 8) {
      for (let bx = 0; bx < w; bx += 8) {
        for (let y = 0; y < 8; y++) {
          const sy = Math.min(h - 1, by + y);
          for (let x = 0; x < 8; x++) block[y * 8 + x] = plane[sy * w + Math.min(w - 1, bx + x)];
        }
        // Forward DCT: rows then columns.
        for (let y = 0; y < 8; y++) {
          for (let u = 0; u < 8; u++) {
            let acc = 0;
            for (let x = 0; x < 8; x++) acc += DCT_COS[u * 8 + x] * block[y * 8 + x];
            tmp[y * 8 + u] = acc;
          }
        }
        for (let u = 0; u < 8; u++) {
          for (let v = 0; v < 8; v++) {
            let acc = 0;
            for (let y = 0; y < 8; y++) acc += DCT_COS[v * 8 + y] * tmp[y * 8 + u];
            const qv = table[v * 8 + u];
            block[v * 8 + u] = Math.round(acc / qv) * qv;
          }
        }
        // Inverse DCT: columns then rows.
        for (let u = 0; u < 8; u++) {
          for (let y = 0; y < 8; y++) {
            let acc = 0;
            for (let v = 0; v < 8; v++) acc += DCT_COS[v * 8 + y] * block[v * 8 + u];
            tmp[y * 8 + u] = acc;
          }
        }
        for (let y = 0; y < 8; y++) {
          const ty = by + y;
          if (ty >= h) break;
          for (let x = 0; x < 8; x++) {
            const tx = bx + x;
            if (tx >= w) break;
            let acc = 0;
            for (let u = 0; u < 8; u++) acc += DCT_COS[u * 8 + x] * tmp[y * 8 + u];
            plane[ty * w + tx] = acc;
          }
        }
      }
    }
  }

  function jpegWear(rgba, w, h, quality) {
    if (!(quality > 0) || quality >= 1 || w < 1 || h < 1) return;
    const n = w * h;
    const cw = Math.ceil(w / 2);
    const ch = Math.ceil(h / 2);
    const Y = new Float64Array(n);
    const Cb = new Float64Array(cw * ch);
    const Cr = new Float64Array(cw * ch);
    const counts = new Float64Array(cw * ch);
    for (let y = 0; y < h; y++) {
      for (let x = 0; x < w; x++) {
        const p = y * w + x;
        const r = rgba[p * 4];
        const g = rgba[p * 4 + 1];
        const b = rgba[p * 4 + 2];
        Y[p] = 0.299 * r + 0.587 * g + 0.114 * b - 128;
        const c = (y >> 1) * cw + (x >> 1);
        Cb[c] += -0.168736 * r - 0.331264 * g + 0.5 * b;
        Cr[c] += 0.5 * r - 0.418688 * g - 0.081312 * b;
        counts[c] += 1;
      }
    }
    for (let i = 0; i < Cb.length; i++) {
      Cb[i] /= counts[i];
      Cr[i] /= counts[i];
    }
    quantisePlane(Y, w, h, quantTable(LUMA_TABLE, quality));
    const chromaTable = quantTable(CHROMA_TABLE, quality);
    quantisePlane(Cb, cw, ch, chromaTable);
    quantisePlane(Cr, cw, ch, chromaTable);
    for (let y = 0; y < h; y++) {
      // Bilinear chroma upsampling with sample centres between the full-size pixels.
      const v = Math.min(ch - 1, Math.max(0, (y - 0.5) / 2));
      const y0 = Math.floor(v);
      const y1 = Math.min(ch - 1, y0 + 1);
      const ty = v - y0;
      for (let x = 0; x < w; x++) {
        const u = Math.min(cw - 1, Math.max(0, (x - 0.5) / 2));
        const x0 = Math.floor(u);
        const x1 = Math.min(cw - 1, x0 + 1);
        const tx = u - x0;
        const lerp2 = (plane) => {
          const a = plane[y0 * cw + x0] + (plane[y0 * cw + x1] - plane[y0 * cw + x0]) * tx;
          const b = plane[y1 * cw + x0] + (plane[y1 * cw + x1] - plane[y1 * cw + x0]) * tx;
          return a + (b - a) * ty;
        };
        const cb = lerp2(Cb);
        const cr = lerp2(Cr);
        const p = y * w + x;
        const yy = Y[p] + 128;
        rgba[p * 4] = yy + 1.402 * cr;
        rgba[p * 4 + 1] = yy - 0.344136 * cb - 0.714136 * cr;
        rgba[p * 4 + 2] = yy + 1.772 * cb;
      }
    }
  }

  // Seven-segment date digits drawn as polygons (no font, so no font licence).
  const SEG = {
    0: 'abcdef', 1: 'bc', 2: 'abged', 3: 'abgcd', 4: 'fgbc', 5: 'afgcd', 6: 'afgedc', 7: 'abc', 8: 'abcdefg', 9: 'abcdfg',
  };
  const SEG_SHAPE = Object.freeze({ width: 0.56, thick: 0.13, gap: 0.2, skew: -0.1 });

  function advance(ch, h) {
    const w = h * SEG_SHAPE.width;
    if (ch === ' ') return w * 0.7;
    if (ch === "'" || ch === ':' || ch === '.') return h * 0.22;
    if (ch === '/') return w * 0.75;
    return w;
  }

  function textWidth(text, h) {
    let total = 0;
    for (const ch of text) total += advance(ch, h) + h * SEG_SHAPE.gap;
    return text.length ? total - h * SEG_SHAPE.gap : 0;
  }

  // Polygons for text, right-aligned so the text ends at x and its baseline is y.
  function segPolygons(text, x, y, h) {
    const w = h * SEG_SHAPE.width;
    const t = h * SEG_SHAPE.thick;
    const gap = h * SEG_SHAPE.gap;
    const skew = SEG_SHAPE.skew;
    const top = y - h;
    const half = h / 2;
    const polys = [];
    const push = (pts) => {
      const out = [];
      for (let i = 0; i < pts.length; i += 2) out.push(pts[i] + skew * (pts[i + 1] - y), pts[i + 1]);
      polys.push(out);
    };
    const seg = (sx, sy, len, horiz) => {
      const a = t / 2;
      const l = len - t * 0.25;
      if (horiz) push([sx + a * 0.2, sy, sx + a, sy - a, sx + l - a, sy - a, sx + l - a * 0.2, sy, sx + l - a, sy + a, sx + a, sy + a]);
      else push([sx, sy + a * 0.2, sx + a, sy + a, sx + a, sy + l - a, sx, sy + l - a * 0.2, sx - a, sy + l - a, sx - a, sy + a]);
    };
    const rect = (rx, ry, rw, rh) => push([rx, ry, rx + rw, ry, rx + rw, ry + rh, rx, ry + rh]);
    let cx = x - textWidth(text, h);
    for (const ch of text) {
      const on = SEG[ch] || '';
      const L = cx + t / 2;
      const R = cx + w - t / 2;
      const T = top + t / 2;
      const M = top + half;
      const B = top + h - t / 2;
      if (on.includes('a')) seg(cx + t * 0.15, T, w - t * 0.3, true);
      if (on.includes('g')) seg(cx + t * 0.15, M, w - t * 0.3, true);
      if (on.includes('d')) seg(cx + t * 0.15, B, w - t * 0.3, true);
      if (on.includes('f')) seg(L, top + t * 0.15, half - t * 0.15, false);
      if (on.includes('b')) seg(R, top + t * 0.15, half - t * 0.15, false);
      if (on.includes('e')) seg(L, M, half - t * 0.15, false);
      if (on.includes('c')) seg(R, M, half - t * 0.15, false);
      if (ch === "'") rect(cx, top, t, h * 0.28);
      if (ch === ':') {
        rect(cx, top + h * 0.25, t, t);
        rect(cx, top + h * 0.68, t, t);
      }
      if (ch === '.') rect(cx, top + h - t, t, t);
      if (ch === '/') push([cx + w * 0.75 - t * 0.6, top, cx + w * 0.75, top, cx + t * 0.6, top + h, cx, top + h]);
      cx += advance(ch, h) + gap;
    }
    return polys;
  }

  function bounds(polys) {
    let x0 = Infinity;
    let y0 = Infinity;
    let x1 = -Infinity;
    let y1 = -Infinity;
    for (const p of polys) {
      for (let i = 0; i < p.length; i += 2) {
        x0 = Math.min(x0, p[i]);
        x1 = Math.max(x1, p[i]);
        y0 = Math.min(y0, p[i + 1]);
        y1 = Math.max(y1, p[i + 1]);
      }
    }
    return [x0, y0, x1, y1];
  }

  const pad2 = (n) => String(n).padStart(2, '0');

  // Date text from a timestamp (ms, local time). Empty when there is no usable date.
  function formatDateText(timestamp, format) {
    const value = Number(timestamp);
    if (!Number.isFinite(value) || value <= 0) return '';
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return '';
    const y = date.getFullYear();
    const m = date.getMonth() + 1;
    const d = date.getDate();
    const resolvedFormat = DATE_FORMATS.includes(format) ? format : DATE_FORMAT_DEFAULT;
    if (resolvedFormat === 'yy') return `'${String(y).slice(2)} ${String(m).padStart(2, ' ')} ${String(d).padStart(2, ' ')}`;
    if (resolvedFormat === 'ymd') return `${y} ${pad2(m)} ${pad2(d)}`;
    return `${y}/${pad2(m)}/${pad2(d)} ${pad2(date.getHours())}:${pad2(date.getMinutes())}`;
  }

  function createScratchCanvas(width, height) {
    if (typeof OffscreenCanvas === 'function') return new OffscreenCanvas(width, height);
    if (typeof document === 'object' && document?.createElement) {
      const canvas = document.createElement('canvas');
      canvas.width = width;
      canvas.height = height;
      return canvas;
    }
    return null;
  }

  function releaseScratchCanvas(canvas) {
    if (!canvas) return;
    try {
      canvas.width = 0;
      canvas.height = 0;
    } catch {
      // Detached canvases may refuse resizing; nothing else holds them.
    }
  }

  const BLEED = Object.freeze({ rgb: [255, 96, 10], alpha: 0.85 });
  const CORE = Object.freeze({ rgb: [255, 166, 48], alpha: 1 });

  function drawInkLayer(ctx, polys, box, sigma, color) {
    const pad = Math.ceil(sigma * 3) + 2;
    const x0 = Math.floor(box[0]) - pad;
    const y0 = Math.floor(box[1]) - pad;
    const w = Math.ceil(box[2]) + pad - x0;
    const h = Math.ceil(box[3]) + pad - y0;
    if (w < 1 || h < 1) return;
    const mask = createScratchCanvas(w, h);
    const mctx = mask?.getContext('2d', { willReadFrequently: true });
    if (!mctx) return;
    mctx.fillStyle = '#fff';
    for (const p of polys) {
      mctx.beginPath();
      mctx.moveTo(p[0] - x0, p[1] - y0);
      for (let i = 2; i < p.length; i += 2) mctx.lineTo(p[i] - x0, p[i + 1] - y0);
      mctx.closePath();
      mctx.fill();
    }
    const img = mctx.getImageData(0, 0, w, h);
    const alpha = new Float32Array(w * h);
    for (let i = 0; i < alpha.length; i++) alpha[i] = img.data[i * 4 + 3] / 255;
    gaussBlur(alpha, w, h, 1, sigma);
    for (let i = 0; i < alpha.length; i++) {
      img.data[i * 4] = color.rgb[0];
      img.data[i * 4 + 1] = color.rgb[1];
      img.data[i * 4 + 2] = color.rgb[2];
      img.data[i * 4 + 3] = Math.min(1, alpha[i]) * color.alpha * 255 + 0.5;
    }
    mctx.putImageData(img, 0, 0);
    ctx.drawImage(mask, x0, y0);
    releaseScratchCanvas(mask);
  }

  // Right-bottom date, height 4.2% of the short side: a soft orange bleed, then the core.
  function stampDate(ctx, W, H, text) {
    if (!text) return;
    const S = Math.min(W, H);
    const h = S * 0.042;
    const polys = segPolygons(text, W - S * 0.055, H - S * 0.05, h);
    if (!polys.length) return;
    const box = bounds(polys);
    drawInkLayer(ctx, polys, box, Math.max(0.6, h * 0.09), BLEED);
    drawInkLayer(ctx, polys, box, Math.max(0.3, h * 0.025), CORE);
  }

  // Size the look is made at: the preset sensor short side, never above the output.
  function planWorkSize(width, height, res) {
    const short = Math.min(width, height);
    let k = Math.min(1, res / short);
    if (width * k * height * k > MAX_WORK_PIXELS) k = Math.sqrt(MAX_WORK_PIXELS / (width * height));
    return {
      width: Math.max(1, Math.round(width * k)),
      height: Math.max(1, Math.round(height * k)),
      scaled: k < 1,
    };
  }

  // Apply the whole stage to a canvas: filter -> date -> JPEG wear, at the sensor size,
  // then back to the canvas size. digicam: { preset, strength, dateOn, dateText, seed }.
  function applyToCanvas(ctx, width, height, digicam, { isInteractivePreview = false } = {}) {
    const state = normalizeState(digicam);
    const preset = presetById(state.preset);
    if (!ctx || !preset || state.strength <= 0 || width < 1 || height < 1) return false;
    const params = mix(preset.p, state.strength / 100);
    const seed = mixSeed(Number(digicam?.seed) >>> 0, 0, preset.id);
    const plan = planWorkSize(width, height, preset.res);
    let workCanvas = null;
    let workCtx = ctx;
    if (plan.scaled) {
      workCanvas = createScratchCanvas(plan.width, plan.height);
      workCtx = workCanvas?.getContext('2d', { willReadFrequently: true });
      if (!workCtx) {
        releaseScratchCanvas(workCanvas);
        workCanvas = null;
        workCtx = ctx;
        plan.width = width;
        plan.height = height;
        plan.scaled = false;
      } else {
        workCtx.imageSmoothingEnabled = true;
        workCtx.imageSmoothingQuality = 'high';
        workCtx.drawImage(ctx.canvas, 0, 0, width, height, 0, 0, plan.width, plan.height);
      }
    }
    const w = plan.width;
    const h = plan.height;
    const image = workCtx.getImageData(0, 0, w, h);
    const out = applyFilter(toFloatRgb(image.data), w, h, params, seed, { full: !isInteractivePreview });
    writeFloatRgb(out, image.data);
    workCtx.putImageData(image, 0, 0);
    const dateText = state.dateOn && typeof digicam?.dateText === 'string' ? digicam.dateText : '';
    if (dateText) stampDate(workCtx, w, h, dateText);
    if (!isInteractivePreview && params.jpeg < 1) {
      const worn = workCtx.getImageData(0, 0, w, h);
      jpegWear(worn.data, w, h, params.jpeg);
      workCtx.putImageData(worn, 0, 0);
    }
    if (workCanvas) {
      ctx.save();
      ctx.globalCompositeOperation = 'copy';
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(workCanvas, 0, 0, w, h, 0, 0, width, height);
      ctx.restore();
      releaseScratchCanvas(workCanvas);
    }
    return true;
  }

  return {
    STRENGTH_MIN, STRENGTH_MAX, STRENGTH_DEFAULT, DATE_FORMATS, NEUTRAL, PRESETS, PRESET_IDS,
    presetById, getDefaultState, normalizeState, isActive, mix, fnv1a, mixSeed, streams,
    gaussBlur, boxRadii, applyFilter, jpegWear, quantTable, segPolygons, textWidth, bounds,
    formatDateText, planWorkSize, applyToCanvas,
  };
});
