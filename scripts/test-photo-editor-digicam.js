'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const Digicam = require('../src/photo-editor-digicam');

// A small synthetic photo: a gradient with a sky-blue square.
function picture(w = 48, h = 32) {
  const d = new Float32Array(w * h * 3);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const i = (y * w + x) * 3;
      d[i] = x / w;
      d[i + 1] = y / h;
      d[i + 2] = 0.5;
      if (x > 10 && x < 20 && y > 8 && y < 18) {
        d[i] = 0.25;
        d[i + 1] = 0.45;
        d[i + 2] = 0.85;
      }
    }
  }
  return d;
}

const mean = (d, c) => {
  let s = 0;
  for (let i = c; i < d.length; i += 3) s += d[i];
  return s / (d.length / 3);
};
const run = (id, seed = 1, strength = 1) =>
  Digicam.applyFilter(picture(), 48, 32, Digicam.mix(Digicam.presetById(id).p, strength), seed, { full: true });

test('has the 11 presets of the web tool, each with a sensor size', () => {
  assert.deepEqual(Digicam.PRESET_IDS, [
    'flash', 'y2016', 'ccd', 'vga', 'indoor', 'green', 'gold', 'skin', 'cool', 'sky', 'paint',
  ]);
  for (const preset of Digicam.PRESETS) {
    assert.ok(preset.res >= 480 && preset.res <= 1200, preset.id);
    assert.ok(['scene', 'color'].includes(preset.group), preset.id);
  }
});

test('normalizes state and treats no preset or zero strength as off', () => {
  assert.deepEqual(Digicam.normalizeState(null), Digicam.getDefaultState());
  assert.deepEqual(
    Digicam.normalizeState({ preset: 'gold', strength: 999, dateOn: false, dateFormat: 'ymdhm' }),
    { preset: 'gold', strength: 150, dateOn: false, dateFormat: 'ymdhm' }
  );
  assert.equal(Digicam.normalizeState({ preset: 'unknown' }).preset, '');
  assert.equal(Digicam.normalizeState({ dateFormat: 'bad' }).dateFormat, 'yy');
  assert.equal(Digicam.isActive({ preset: '' }), false);
  assert.equal(Digicam.isActive({ preset: 'flash', strength: 0 }), false);
  assert.equal(Digicam.isActive({ preset: 'flash', strength: 40 }), true);
});

test('strength 0 is neutral and keeps the photo', () => {
  const src = picture();
  const params = Digicam.mix(Digicam.presetById('flash').p, 0);
  assert.deepEqual({ ...params, hue: [] }, { ...Digicam.NEUTRAL, wb: [1, 1, 1], lift: [0, 0, 0], hue: [] });
  const out = Digicam.applyFilter(src, 48, 32, params, 3, { full: true });
  for (let i = 0; i < src.length; i++) assert.ok(Math.abs(out[i] - src[i]) < 1e-6);
});

test('is deterministic for a seed and changes grain with another seed', () => {
  assert.deepEqual(run('flash', 7), run('flash', 7));
  assert.notDeepEqual(run('flash', 8), run('flash', 7));
});

test('moves colour the way each preset says', () => {
  const src = picture();
  const indoor = run('indoor');
  assert.ok(mean(indoor, 0) - mean(indoor, 2) > mean(src, 0) - mean(src, 2), 'indoor is warmer');
  const cool = run('cool');
  assert.ok(mean(cool, 2) - mean(cool, 0) > mean(src, 2) - mean(src, 0), 'cool is bluer');
  const y2016 = run('y2016');
  const darkest = Math.min(...y2016.filter((_, i) => i % 3 === 1));
  assert.ok(darkest > 0.04, 'y2016 lifts the blacks');
});

test('JPEG wear keeps a flat colour and blocks detail at low quality', () => {
  const w = 16;
  const h = 16;
  const flat = new Uint8ClampedArray(w * h * 4);
  for (let p = 0; p < w * h; p++) flat.set([120, 80, 200, 255], p * 4);
  Digicam.jpegWear(flat, w, h, 0.42);
  for (let p = 0; p < w * h; p++) {
    assert.ok(Math.abs(flat[p * 4] - 120) <= 3);
    assert.ok(Math.abs(flat[p * 4 + 2] - 200) <= 3);
    assert.equal(flat[p * 4 + 3], 255);
  }
  const noisy = new Uint8ClampedArray(w * h * 4);
  for (let p = 0; p < w * h; p++) {
    const v = (p * 97) % 256;
    noisy.set([v, v, v, 128], p * 4);
  }
  const before = noisy.slice();
  Digicam.jpegWear(noisy, w, h, 0.42);
  let diff = 0;
  for (let p = 0; p < w * h; p++) diff += Math.abs(noisy[p * 4] - before[p * 4]);
  assert.ok(diff / (w * h) > 10, 'fine detail is lost');
  assert.equal(noisy[3], 128, 'alpha is untouched');
  assert.deepEqual(Digicam.quantTable([16], 0.5), [16]);
  assert.deepEqual(Digicam.quantTable([16], 1), [1]);
});

test('formats the burned-in date like the web tool', () => {
  const stamp = new Date(2026, 0, 5, 9, 7).getTime();
  assert.equal(Digicam.formatDateText(stamp, 'yy'), "'26  1  5");
  assert.equal(Digicam.formatDateText(stamp, 'ymd'), '2026 01 05');
  assert.equal(Digicam.formatDateText(stamp, 'ymdhm'), '2026/01/05 09:07');
  assert.equal(Digicam.formatDateText(0, 'yy'), '');
  assert.equal(Digicam.formatDateText('x', 'yy'), '');
});

test('draws the date as right-aligned seven-segment polygons', () => {
  const polys = Digicam.segPolygons("'26 12 12", 1000, 700, 40);
  assert.ok(polys.length > 10);
  const [x0, y0, x1, y1] = Digicam.bounds(polys);
  // The italic skew moves the top of the digits right by up to 0.1 x height.
  assert.ok(x1 <= 1000 + 40 * 0.1 + 1 && x1 > 990);
  assert.ok(y1 <= 700 + 4 && y0 >= 700 - 40 - 4);
  assert.ok(x0 > 1000 - Digicam.textWidth("'26 12 12", 40) - 8);
});

test('plans the work size from the preset sensor size', () => {
  assert.deepEqual(Digicam.planWorkSize(3840, 2160, 1200), { width: 2133, height: 1200, scaled: true });
  assert.deepEqual(Digicam.planWorkSize(1920, 1080, 1200), { width: 1920, height: 1080, scaled: false });
  assert.deepEqual(Digicam.planWorkSize(1920, 1080, 480), { width: 853, height: 480, scaled: true });
});
