// Run with: electron scripts/smoke-photo-editor-digicam.js
// Heisei digicam look in the photo editor: labels in three languages, the panel in
// every design (with a chosen and a hovered filter), worker and main renderer
// giving the same pixels, the burned-in date and a real save through the save button
// (only the native save dialog is stubbed).
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const os = require('node:os');

const { app, BrowserWindow, dialog } = require('electron');
const { initDatabase } = require('../src/db');
const { createRetouchPresetFixturePng } = require('./fixtures/retouch-preset-fixture');

const REPO_ROOT = path.resolve(__dirname, '..');
const VIEWPORT = { width: 1600, height: 1000 };
const SMOKE_ROOT = fs.mkdtempSync(path.join(os.tmpdir(), 'worldshot-digicam-'));
const RUN_ID = path.basename(SMOKE_ROOT);
const SMOKE_HOME = path.join(SMOKE_ROOT, 'Home');
const SMOKE_APPDATA = path.join(SMOKE_ROOT, 'AppData', 'Roaming');
const SMOKE_LOCALAPPDATA = path.join(SMOKE_ROOT, 'AppData', 'Local');
const OUTPUT_DIR = path.join(REPO_ROOT, 'out', 'smoke-digicam', RUN_ID);
const SKINS = ['legacy', 'next', 'hc', 'noir', 'chocomint', 'soda'];
const PRESET_IDS = ['flash', 'y2016', 'ccd', 'vga', 'indoor', 'green', 'gold', 'skin', 'cool', 'sky', 'paint'];
const TAKEN_AT = new Date(2026, 6, 18, 12, 0, 0);
const savedFiles = [];
let nextSavePath = null;

for (const dir of [SMOKE_APPDATA, SMOKE_LOCALAPPDATA, OUTPUT_DIR,
  path.join(SMOKE_HOME, 'Documents'), path.join(SMOKE_HOME, 'Pictures'), path.join(SMOKE_ROOT, 'Saved')]) {
  fs.mkdirSync(dir, { recursive: true });
}
process.env.APPDATA = SMOKE_APPDATA;
process.env.LOCALAPPDATA = SMOKE_LOCALAPPDATA;
process.env.WORLDSHOT_APPDATA_ROOT = SMOKE_APPDATA;
process.env.WORLDSHOT_HOME_ROOT = SMOKE_HOME;
process.env.WORLDSHOT_LOCALAPPDATA_ROOT = SMOKE_LOCALAPPDATA;
app.setPath('home', SMOKE_HOME);
app.setPath('documents', path.join(SMOKE_HOME, 'Documents'));
app.setPath('pictures', path.join(SMOKE_HOME, 'Pictures'));
app.setPath('appData', SMOKE_APPDATA);
app.setPath('userData', path.join(SMOKE_APPDATA, 'WorldShot Log'));

dialog.showSaveDialog = async () => {
  assert(nextSavePath, 'Unexpected save dialog');
  const filePath = nextSavePath;
  nextSavePath = null;
  savedFiles.push(filePath);
  return { canceled: false, filePath };
};

function seedIsolatedData() {
  const dataDir = path.join(SMOKE_APPDATA, 'WorldShot Log', 'data');
  const sampleDir = path.join(SMOKE_ROOT, 'SamplePhotos');
  fs.mkdirSync(dataDir, { recursive: true });
  fs.mkdirSync(sampleDir, { recursive: true });
  const samplePhotoPath = path.join(sampleDir, 'VRChat_2026-07-18_12-00-00.000_1920x1080.png');
  fs.writeFileSync(samplePhotoPath, createRetouchPresetFixturePng());
  const db = initDatabase(path.join(dataDir, 'app.sqlite'));
  const nowIso = new Date().toISOString();
  db.insertOrUpdatePhoto({
    filePath: samplePhotoPath,
    fileName: path.basename(samplePhotoPath),
    fileHash: 'photo-editor-digicam-smoke-photo',
    takenAt: '2026/07/18 12:00:00',
    takenAtTimestamp: TAKEN_AT.getTime(),
    groupDate: '2026/07/18',
    year: 2026,
    month: 7,
    day: 18,
    worldId: 'wrld_photo_editor_digicam_smoke',
    worldName: 'digicam smoke',
    worldNameManual: null,
    worldUrl: 'https://vrchat.com/home/world/wrld_photo_editor_digicam_smoke',
    thumbnailPath: samplePhotoPath,
    imageWidth: 1920,
    imageHeight: 1080,
    resolutionTier: 'FHD',
    orientationTier: 'landscape',
    printNoteText: '',
    memoText: '',
    createdAt: nowIso,
    updatedAt: nowIso,
  });
  db.close();
  return { samplePhotoPath };
}

const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

async function until(label, check, timeoutMs = 30000) {
  const startedAt = Date.now();
  let last = null;
  while (Date.now() - startedAt < timeoutMs) {
    last = await check();
    if (last && (typeof last !== 'object' || last.ready !== false)) return last;
    await wait(120);
  }
  throw new Error(`Timed out: ${label}. Last value: ${JSON.stringify(last)}`);
}

async function runInPage(win, script) {
  let timeout;
  try {
    return await Promise.race([
      win.webContents.executeJavaScript(script),
      new Promise((_, reject) => {
        timeout = setTimeout(() => reject(new Error('Renderer operation timed out')), 60000);
      }),
    ]);
  } finally {
    clearTimeout(timeout);
  }
}

async function capture(win, name, rect) {
  await wait(200);
  let lastError = null;
  for (let attempt = 1; attempt <= 3; attempt += 1) {
    try {
      const image = await win.capturePage(rect);
      const filePath = path.join(OUTPUT_DIR, `${name}.png`);
      fs.writeFileSync(filePath, image.toPNG());
      return filePath;
    } catch (error) {
      lastError = error;
      await wait(500 * attempt);
    }
  }
  throw lastError;
}

// Waits until the preview canvas stops changing after an edit.
async function waitForStablePreview(win, previousHash) {
  let stable = 0;
  let last = null;
  return until('stable preview', async () => {
    const hash = await runInPage(win, 'window.__digicamSmoke.canvasHash()');
    stable = hash === last && hash !== previousHash ? stable + 1 : 0;
    last = hash;
    return stable >= 3 ? hash : { ready: false, hash };
  });
}

async function openEditor(win) {
  await until('photo card', () => runInPage(win, "Boolean(document.querySelector('.photo-card'))"));
  // The one-time release notice would cover the screenshots.
  await wait(800);
  await runInPage(win, '(() => { markWhatsNewSeen(); closeWhatsNewModal(); return true; })()');
  await wait(400);
  await runInPage(win, "document.querySelector('.photo-card').click()");
  await until('photo modal', () => runInPage(win, "Boolean(document.querySelector('#image-modal:not(.hidden)'))"));
  await runInPage(win, "document.getElementById('modal-edit-photo-btn').click()");
  await until('editor image', () => runInPage(win,
    "Boolean(document.querySelector('#photo-editor-modal:not(.hidden)') && photoEditorState?.sourceImage)"));
  await runInPage(win, `(() => {
    setPhotoEditorAccordionOpen('digicam', true);
    const h = window.__digicamSmoke = { workerCalls: 0 };
    const realWorkerRender = requestPhotoEditorWorkerRender;
    requestPhotoEditorWorkerRender = (...args) => { h.workerCalls += 1; return realWorkerRender(...args); };
    h.canvasHash = () => {
      const canvas = document.getElementById('photo-editor-canvas');
      const data = canvas.getContext('2d', { willReadFrequently: true })
        .getImageData(0, 0, canvas.width, canvas.height).data;
      let hash = 2166136261;
      for (let i = 0; i < data.length; i += 64) hash = Math.imul(hash ^ data[i] ^ (data[i + 2] << 8), 16777619);
      return (hash >>> 0).toString(16) + ':' + canvas.width + 'x' + canvas.height;
    };
    h.pixels = async (dataUrl) => {
      const image = new Image();
      image.src = dataUrl;
      await image.decode();
      const canvas = document.createElement('canvas');
      canvas.width = image.naturalWidth;
      canvas.height = image.naturalHeight;
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      ctx.drawImage(image, 0, 0);
      return ctx.getImageData(0, 0, canvas.width, canvas.height);
    };
    h.exportPixels = async () => {
      commitPhotoEditorHistoryMutation();
      const settings = normalizePhotoEditorExportSettings({ format: 'png', quality: 92, maxEdge: 0 });
      const before = h.workerCalls;
      const rendered = await renderPhotoEditorExportDataUrl(document.createElement('canvas'), settings, {});
      return { image: await h.pixels(rendered.dataUrl), viaWorker: h.workerCalls > before };
    };
    h.mainPixels = () => {
      const canvas = document.createElement('canvas');
      renderPhotoEditorToCanvas(canvas, { maxEdge: null });
      return canvas.getContext('2d', { willReadFrequently: true }).getImageData(0, 0, canvas.width, canvas.height);
    };
    h.diff = (a, b) => {
      let sum = 0;
      let max = 0;
      for (let i = 0; i < a.data.length; i += 4) {
        for (let c = 0; c < 3; c++) {
          const d = Math.abs(a.data[i + c] - b.data[i + c]);
          sum += d;
          if (d > max) max = d;
        }
      }
      return { mean: sum / (a.data.length / 4 * 3), max };
    };
    // Orange ink in the date corner (right-bottom, 4.2% of the short side high).
    h.orange = (image) => {
      const S = Math.min(image.width, image.height);
      const x1 = Math.round(image.width - S * 0.04);
      const x0 = Math.round(x1 - S * 0.42);
      const y1 = Math.round(image.height - S * 0.035);
      const y0 = Math.round(y1 - S * 0.07);
      let count = 0;
      for (let y = y0; y < y1; y++) {
        for (let x = x0; x < x1; x++) {
          const i = (y * image.width + x) * 4;
          const r = image.data[i]; const g = image.data[i + 1]; const b = image.data[i + 2];
          if (r > 200 && g > 70 && g < 210 && b < 110 && r - b > 120) count += 1;
        }
      }
      return count;
    };
    h.stats = (image) => {
      let r = 0; let b = 0; let lum = 0;
      for (let i = 0; i < image.data.length; i += 4) {
        r += image.data[i]; b += image.data[i + 2];
        lum += 0.299 * image.data[i] + 0.587 * image.data[i + 1] + 0.114 * image.data[i + 2];
      }
      const n = image.data.length / 4;
      return { warmth: (r - b) / n, lum: lum / n, width: image.width, height: image.height };
    };
    return true;
  })()`);
  await wait(400);
}

async function checkLanguages(win) {
  const results = {};
  for (const language of ['ja', 'en', 'ko']) {
    await runInPage(win, `window.WorldShotI18n.setLanguage(${JSON.stringify(language)})`);
    await wait(300);
    results[language] = await runInPage(win, `(() => ({
      heading: document.querySelector('[data-photo-editor-accordion-toggle="digicam"] span').textContent.trim(),
      strength: document.querySelector('#photo-editor-digicam-strength').closest('.photo-editor-slider-row')
        .querySelector('.photo-editor-slider-label span').textContent.trim(),
      date: document.getElementById('photo-editor-digicam-date-toggle').textContent.trim(),
      note: document.getElementById('photo-editor-digicam-note').textContent.trim(),
      groups: Array.from(document.querySelectorAll('.photo-editor-digicam-group-title')).map((el) => el.textContent.trim()),
      buttons: Array.from(document.querySelectorAll('[data-photo-editor-digicam]')).map((button) => ({
        id: button.dataset.photoEditorDigicam, label: button.textContent.trim(), title: button.title,
      })),
    }))()`);
  }
  await runInPage(win, "window.WorldShotI18n.setLanguage('ja')");
  await wait(200);
  const japanese = /[぀-ヿ㐀-鿿]/;
  assert.deepEqual(results.ja.buttons.map((item) => item.id), PRESET_IDS);
  assert.equal(results.ja.heading, '平成デジカメ');
  for (const language of ['en', 'ko']) {
    const r = results[language];
    for (const text of [r.heading, r.strength, r.date, r.note, ...r.groups]) {
      assert(!japanese.test(text), `${language}: untranslated "${text}"`);
    }
    r.buttons.forEach((item, index) => {
      assert(!japanese.test(item.label), `${language}: untranslated label ${item.label}`);
      assert(!japanese.test(item.title), `${language}: untranslated note ${item.title}`);
      assert.notEqual(item.label, results.ja.buttons[index].label);
    });
  }
  assert(/[가-힣]/.test(results.ko.heading));
  return results;
}

async function checkSkins(win) {
  const shots = [];
  await runInPage(win, "updatePhotoEditorDigicamState({ preset: 'flash' })");
  for (const skin of SKINS) {
    await runInPage(win, `applyUiSkin(${JSON.stringify(skin)})`);
    await wait(500);
    for (const language of ['ja', 'en', 'ko']) {
      await runInPage(win, `window.WorldShotI18n.setLanguage(${JSON.stringify(language)})`);
      await wait(200);
      const layout = await runInPage(win, `(() => {
        const panel = document.getElementById('photo-editor-digicam-panel');
        const panelRect = panel.getBoundingClientRect();
        const items = Array.from(panel.querySelectorAll('button, select, input, .photo-editor-digicam-group-title'));
        return {
          overflow: items.filter((el) => el.scrollWidth > el.clientWidth + 1).map((el) => el.textContent.trim() || el.id),
          // Every editor range keeps the 2px default margin of Chromium, so allow 3px.
          outside: items.filter((el) => {
            const r = el.getBoundingClientRect();
            return r.left < panelRect.left - 3 || r.right > panelRect.right + 3;
          }).map((el) => el.textContent.trim() || el.id),
        };
      })()`);
      assert.deepEqual(layout.overflow, [], `${skin}/${language}: clipped controls`);
      assert.deepEqual(layout.outside, [], `${skin}/${language}: controls outside the panel`);
    }
    await runInPage(win, "window.WorldShotI18n.setLanguage('ja')");
    await wait(200);
    const target = await runInPage(win, `(() => {
      const section = document.querySelector('[data-photo-editor-accordion="digicam"]');
      section.scrollIntoView({ block: 'start' });
      const hover = document.querySelector('[data-photo-editor-digicam="gold"]').getBoundingClientRect();
      const active = document.querySelector('[data-photo-editor-digicam="flash"]');
      const s = getComputedStyle(active);
      const h = getComputedStyle(document.querySelector('[data-photo-editor-digicam="gold"]'));
      const rect = section.getBoundingClientRect();
      return {
        hover: { x: Math.round(hover.left + hover.width / 2), y: Math.round(hover.top + hover.height / 2) },
        rect: { x: Math.max(0, Math.floor(rect.left) - 8), y: Math.max(0, Math.floor(rect.top) - 8),
          width: Math.ceil(rect.width) + 16, height: Math.min(Math.ceil(rect.height) + 16, ${VIEWPORT.height}) },
        activeColors: [s.backgroundColor, s.color], idleColors: [h.backgroundColor, h.color],
      };
    })()`);
    assert.notDeepEqual(target.activeColors, target.idleColors, `${skin}: the chosen filter must look different`);
    await wait(200);
    win.webContents.sendInputEvent({ type: 'mouseMove', x: target.hover.x, y: target.hover.y });
    await wait(300);
    shots.push(await capture(win, `panel-${skin}`, target.rect));
    win.webContents.sendInputEvent({ type: 'mouseMove', x: 5, y: 5 });
  }
  await runInPage(win, "applyUiSkin('hc')");
  await wait(300);
  return shots;
}

async function main() {
  console.log('[digicam-smoke] output: ' + OUTPUT_DIR);
  const seeded = seedIsolatedData();
  require('../src/index.js');
  const win = await until('application window', () => BrowserWindow.getAllWindows().find((w) => !w.isDestroyed()));
  win.webContents.setBackgroundThrottling(false);
  win.webContents.on('console-message', (event) => {
    if (event.level === 'error' || event.level === 3) console.log('[renderer error] ' + event.message);
  });
  win.setSize(VIEWPORT.width, VIEWPORT.height);
  await until('renderer startup', () => runInPage(win,
    "Boolean(window.WorldShotI18n && typeof PhotoEditorDigicam === 'object' && document.querySelector('.photo-card'))"));
  await openEditor(win);

  const languages = await checkLanguages(win);
  const original = await runInPage(win, '(async () => { const r = await window.__digicamSmoke.exportPixels(); return window.__digicamSmoke.stats(r.image); })()');
  const originalHash = await runInPage(win, 'window.__digicamSmoke.canvasHash()');

  // Choose a filter with the button, as a user does.
  await runInPage(win, "document.querySelector('[data-photo-editor-digicam=\"flash\"]').click()");
  const flashHash = await waitForStablePreview(win, originalHash);
  const state = await runInPage(win, '({ ...photoEditorState.digicam })');
  assert.deepEqual(state, { preset: 'flash', strength: 100, dateOn: true, dateFormat: 'yy' });
  await capture(win, 'editor-flash');

  // Worker and main renderer give the same pixels; the date is burned in.
  const parity = await runInPage(win, `(async () => {
    const h = window.__digicamSmoke;
    const exported = await h.exportPixels();
    const main = h.mainPixels();
    return { viaWorker: exported.viaWorker, diff: h.diff(exported.image, main),
      orange: h.orange(exported.image), stats: h.stats(exported.image) };
  })()`);
  assert.equal(parity.viaWorker, true, 'Export must use the worker when it is available');
  assert(parity.diff.mean < 0.5 && parity.diff.max <= 8, 'Worker and main renderer differ: ' + JSON.stringify(parity.diff));
  assert(parity.orange > 200, 'Expected the orange date in the corner: ' + parity.orange);
  assert.equal(parity.stats.width, 1920);
  assert.equal(parity.stats.height, 1080);

  // Date off removes the ink; strength 0 gives back the original.
  await runInPage(win, "document.getElementById('photo-editor-digicam-date-toggle').click()");
  await waitForStablePreview(win, flashHash);
  const noDate = await runInPage(win, '(async () => { const h = window.__digicamSmoke; return h.orange((await h.exportPixels()).image); })()');
  assert(noDate < parity.orange / 10, `Date off still shows ink: ${noDate} vs ${parity.orange}`);
  assert.equal(await runInPage(win, "document.getElementById('photo-editor-digicam-date-format').disabled"), true);
  await runInPage(win, "document.getElementById('photo-editor-digicam-date-toggle').click()");

  const zero = await runInPage(win, `(async () => {
    const h = window.__digicamSmoke;
    updatePhotoEditorDigicamState({ strength: 0 });
    return h.stats((await h.exportPixels()).image);
  })()`);
  assert.deepEqual(zero, original, 'Strength 0 must leave the photo as it was');
  await runInPage(win, 'updatePhotoEditorDigicamState({ strength: 100 })');

  // A warm and a cool filter move the colour apart, and undo restores the previous filter.
  const colours = await runInPage(win, `(async () => {
    const h = window.__digicamSmoke;
    applyPhotoEditorDigicamPreset('indoor');
    const indoor = h.stats((await h.exportPixels()).image);
    applyPhotoEditorDigicamPreset('cool');
    const cool = h.stats((await h.exportPixels()).image);
    document.getElementById('photo-editor-undo-btn').click();
    return { indoor, cool, afterUndo: photoEditorState.digicam.preset };
  })()`);
  assert(colours.indoor.warmth > colours.cool.warmth + 10, JSON.stringify(colours));
  assert.equal(colours.afterUndo, 'indoor');

  const skins = await checkSkins(win);

  // Real save through the save button (format JPEG), with only the dialog stubbed.
  await runInPage(win, `(() => {
    updatePhotoEditorDigicamState({ preset: 'flash', dateFormat: 'ymd' });
    photoEditorState.exportSettings = normalizePhotoEditorExportSettings({ format: 'jpeg', quality: 92, maxEdge: 0 });
    syncPhotoEditorExportControls();
    commitPhotoEditorHistoryMutation();
    return true;
  })()`);
  nextSavePath = path.join(SMOKE_ROOT, 'Saved', 'digicam-flash.jpg');
  const expectedPath = nextSavePath;
  await runInPage(win, "document.getElementById('photo-editor-save-btn').click()");
  await until('saved file', () => fs.existsSync(expectedPath) && fs.statSync(expectedPath).size > 0 && nextSavePath === null, 60000);
  await until('editor closed after save', () => runInPage(win,
    "document.getElementById('photo-editor-modal').classList.contains('hidden') || !photoEditorState"), 30000);
  const savedBytes = fs.readFileSync(expectedPath);
  assert.equal(savedBytes.subarray(0, 3).toString('hex'), 'ffd8ff', 'Saved file must be a JPEG');
  const saved = await runInPage(win, `(async () => {
    const h = window.__digicamSmoke;
    const image = await h.pixels('data:image/jpeg;base64,${savedBytes.toString('base64')}');
    return { stats: h.stats(image), orange: h.orange(image) };
  })()`);
  assert.equal(saved.stats.width, 1920);
  assert.equal(saved.stats.height, 1080);
  assert(saved.orange > 200, 'Saved photo must carry the date: ' + saved.orange);
  assert(Math.abs(saved.stats.lum - original.lum) > 1 || Math.abs(saved.stats.warmth - original.warmth) > 1,
    'Saved photo must differ from the original');

  const result = {
    ok: true, runId: RUN_ID, samplePhotoPath: seeded.samplePhotoPath, savedFiles,
    original, parity, noDate, colours, saved, skins,
    languages: Object.fromEntries(Object.entries(languages).map(([k, v]) => [k, { heading: v.heading, labels: v.buttons.map((b) => b.label) }])),
  };
  fs.writeFileSync(path.join(OUTPUT_DIR, 'result.json'), JSON.stringify(result, null, 2));
  console.log('Photo editor digicam smoke passed: ' + OUTPUT_DIR);
  app.quit();
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
  app.exit(1);
});
