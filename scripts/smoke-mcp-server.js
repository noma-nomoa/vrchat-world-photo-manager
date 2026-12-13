// Run with: node node_modules/electron/cli.js scripts/smoke-mcp-server.js
// Start the real main process with an isolated profile whose MCP settings
// are switched on, then talk to the server over HTTP like an AI client.
// It waits for the port, not for the renderer, so it also passes while the
// screen is off. No user database, user files, or external network are used.
const assert = require('node:assert/strict');
const fs = require('node:fs');
const net = require('node:net');
const os = require('node:os');
const path = require('node:path');
const { createHash } = require('node:crypto');
const { app, dialog, nativeImage, session } = require('electron');
const Database = require('better-sqlite3');
const { initDatabase } = require('../src/db');

const SMOKE_ROOT = fs.mkdtempSync(path.join(os.tmpdir(), 'worldshot-mcp-'));
const PROFILE_DIR = path.join(SMOKE_ROOT, 'Profile');
const APPDATA_DIR = path.join(PROFILE_DIR, 'AppData', 'Roaming');
const LOCALAPPDATA_DIR = path.join(PROFILE_DIR, 'AppData', 'Local');
const TEMP_DIR = path.join(SMOKE_ROOT, 'Temp');
const DATA_DIR = path.join(APPDATA_DIR, 'WorldShot Log', 'data');
const FIXTURE_DIR = path.join(SMOKE_ROOT, 'Fixtures');
const TOKEN = createHash('sha256').update(SMOKE_ROOT).digest('base64url');
const W1 = 'wrld_11111111-1111-4111-8111-111111111111';
const W2 = 'wrld_22222222-2222-4222-8222-222222222222';
let finished = false;

function finish(exitCode, error = null) {
  if (finished) return;
  finished = true;
  if (error) process.stderr.write(`${error.stack || error}\n`);
  else process.stdout.write('MCP server smoke passed\n');
  app.exit(exitCode);
}

process.on('uncaughtException', (error) => finish(1, error));
process.on('unhandledRejection', (reason) => finish(1, reason));
const watchdog = setTimeout(() => finish(1, new Error('Timed out: MCP smoke')), 90000);
watchdog.unref?.();

for (const directory of [PROFILE_DIR, APPDATA_DIR, LOCALAPPDATA_DIR, TEMP_DIR, DATA_DIR, FIXTURE_DIR]) {
  fs.mkdirSync(directory, { recursive: true });
}
process.env.APPDATA = process.env.WORLDSHOT_APPDATA_ROOT = APPDATA_DIR;
process.env.LOCALAPPDATA = process.env.WORLDSHOT_LOCALAPPDATA_ROOT = LOCALAPPDATA_DIR;
process.env.USERPROFILE = PROFILE_DIR;
process.env.WORLDSHOT_HOME_ROOT = PROFILE_DIR;
process.env.TEMP = process.env.TMP = TEMP_DIR;
app.setPath('home', PROFILE_DIR);
app.setPath('appData', APPDATA_DIR);
app.setPath('userData', path.dirname(DATA_DIR));
app.setPath('temp', TEMP_DIR);

function findFreePort() {
  return new Promise((resolve, reject) => {
    const probe = net.createServer();
    probe.once('error', reject);
    probe.listen(0, '127.0.0.1', () => {
      const { port } = probe.address();
      probe.close(() => resolve(port));
    });
  });
}

function seedDatabase() {
  const db = initDatabase(path.join(DATA_DIR, 'app.sqlite'));
  try {
    const photos = [
      { worldId: W1, worldName: 'Smoke Cafe', day: 1, favorite: true, memo: 'meet up' },
      { worldId: W1, worldName: 'Smoke Cafe', day: 2, favorite: false, memo: null },
      { worldId: W2, worldName: 'Smoke Lake', day: 3, favorite: false, memo: null },
    ];
    photos.forEach((entry, index) => {
      const filePath = path.join(FIXTURE_DIR, `smoke-${index}.png`);
      const pixels = Buffer.alloc(16 * 12 * 4, 90 + index);
      const bytes = nativeImage.createFromBitmap(pixels, { width: 16, height: 12 }).toPNG();
      fs.writeFileSync(filePath, bytes);
      const timestamp = `2026-06-0${entry.day}T00:00:00.000Z`;
      const record = db.insertOrUpdatePhoto({
        filePath, fileName: path.basename(filePath),
        fileHash: createHash('sha256').update(bytes).digest('hex'),
        takenAt: `2026/06/0${entry.day} 00:00:00`, takenAtTimestamp: Date.parse(timestamp),
        // The app stores group_date as YYYY/MM/DD (formatGroupDate); the tools speak YYYY-MM-DD.
        groupDate: `2026/06/0${entry.day}`, year: 2026, month: 6, day: entry.day,
        worldId: entry.worldId, worldName: entry.worldName, worldNameManual: null,
        worldUrl: `https://vrchat.com/home/world/${entry.worldId}`,
        thumbnailPath: filePath, imageWidth: 16, imageHeight: 12,
        resolutionTier: 'other', orientationTier: 'landscape',
        printNoteText: index === 0 ? 'smoke print note' : null, memoText: entry.memo,
        createdAt: timestamp, updatedAt: timestamp,
      });
      if (entry.favorite) db.updateFavoriteStatus(record.id, true);
      if (index === 0) db.replacePhotoTags(record.id, [{ name: 'smoke label', colorHex: '#14B8A6' }]);
    });
    db.upsertWorldMetadata({
      worldId: W1, sourceUrl: `https://vrchat.com/home/world/${W1}`,
      worldNameOfficial: 'Smoke Cafe Official', worldDescription: 'A test world',
      worldTags: ['smoke'], authorId: 'usr_smoke', authorName: 'Smoke Author',
      releaseStatus: 'public', fetchStatus: 'success',
      fetchedAt: '2026-06-01T00:00:00.000Z', lastAttemptedAt: '2026-06-01T00:00:00.000Z',
    });
  } finally {
    db.close();
  }
}

let nextId = 1;
const localFetch = globalThis.fetch;
// The app must not reach the network during the smoke; only this script
// talks to the local server.
globalThis.fetch = async (input) => {
  throw new Error(`External network is disabled in the MCP smoke: ${String(input)}`);
};

async function rpc(port, method, params) {
  const response = await localFetch(`http://127.0.0.1:${port}/mcp`, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${TOKEN}`,
      'Content-Type': 'application/json',
      Accept: 'application/json, text/event-stream',
    },
    body: JSON.stringify({ jsonrpc: '2.0', id: nextId++, method, ...(params ? { params } : {}) }),
  });
  assert.equal(response.status, 200, `${method} status`);
  const body = await response.json();
  assert.equal(body.error, undefined, `${method}: ${JSON.stringify(body.error)}`);
  return body.result;
}

async function callTool(port, name, args = {}) {
  const result = await rpc(port, 'tools/call', { name, arguments: args });
  const text = result.content[0].text;
  assert.equal(text.includes(FIXTURE_DIR), false, `${name} must not return file paths`);
  assert.equal(/smoke-\d\.png/.test(text), false, `${name} must not return file names`);
  assert.equal(text.includes('smoke print note'), false, `${name} must not return print notes`);
  assert.equal(result.isError, false, `${name}: ${text}`);
  return JSON.parse(text);
}

async function waitForServer(port) {
  const deadline = Date.now() + 60000;
  while (Date.now() < deadline) {
    try {
      return await rpc(port, 'initialize', {
        protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'smoke', version: '1' },
      });
    } catch {
      await new Promise((resolve) => setTimeout(resolve, 250));
    }
  }
  throw new Error('Timed out waiting for the MCP server');
}

async function main() {
  await app.whenReady();
  session.defaultSession.webRequest.onBeforeRequest(
    { urls: ['http://*/*', 'https://*/*', 'ws://*/*', 'wss://*/*'] },
    (details, callback) => callback({ cancel: !details.url.startsWith('http://127.0.0.1') })
  );
  dialog.showMessageBox = async () => ({ response: 0 });
  app.on('browser-window-created', (_event, window) => window.hide());

  const port = await findFreePort();
  seedDatabase();
  fs.writeFileSync(path.join(DATA_DIR, 'mcp-settings.json'),
    JSON.stringify({ enabled: true, allowWrite: true, port, token: TOKEN }));
  require('../src/index');

  const initialized = await waitForServer(port);
  assert.equal(initialized.protocolVersion, '2025-06-18');
  assert.equal(initialized.serverInfo.name, 'worldshot-log');

  const unauthorized = await localFetch(`http://127.0.0.1:${port}/mcp`, {
    method: 'POST', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ jsonrpc: '2.0', id: 0, method: 'ping' }),
  });
  assert.equal(unauthorized.status, 401);

  const tools = await rpc(port, 'tools/list');
  assert.deepEqual(tools.tools.map((tool) => tool.name),
    ['get_library_summary', 'list_worlds', 'search_photos', 'get_photo', 'get_world',
      'set_photo_favorite', 'set_photo_memo', 'update_photo_labels']);

  const summary = await callTool(port, 'get_library_summary');
  assert.equal(summary.photoCount, 3);
  assert.equal(summary.worldCount, 2);
  assert.equal(summary.favoriteCount, 1);
  assert.deepEqual(summary.labels, [{ name: 'smoke label', photoCount: 1 }]);
  assert.equal(summary.firstDate, '2026-06-01');
  assert.equal(summary.latestDate, '2026-06-03');

  const worlds = await callTool(port, 'list_worlds');
  assert.equal(worlds.total, 2);
  assert.equal(worlds.worlds[0].worldId, W1);
  assert.equal(worlds.worlds[0].authorName, 'Smoke Author');
  assert.equal(worlds.worlds[0].dayCount, 2);

  const firstTwoDays = await callTool(port, 'list_worlds', { dateFrom: '2026-06-01', dateTo: '2026-06-02' });
  assert.equal(firstTwoDays.total, 1, 'a date range must match stored YYYY/MM/DD dates');
  assert.equal(firstTwoDays.worlds[0].latestDate, '2026-06-02');
  const fromThird = await callTool(port, 'search_photos', { dateFrom: '2026-06-03' });
  assert.equal(fromThird.total, 1);

  const found = await callTool(port, 'search_photos', { query: 'meet', favorite: true });
  assert.equal(found.total, 1);
  const photo = await callTool(port, 'get_photo', { photoId: found.photos[0].id });
  assert.equal(photo.labels[0], 'smoke label');
  assert.equal(photo.world.description, 'A test world');

  const world = await callTool(port, 'get_world', { worldId: W1 });
  assert.equal(world.photoCount, 2);
  assert.equal(world.officialName, 'Smoke Cafe Official');

  const badInput = await rpc(port, 'tools/call', { name: 'get_world', arguments: { worldId: 'nope' } });
  assert.equal(badInput.isError, true);

  // Changes, allowed by the settings file above.
  const lake = await callTool(port, 'search_photos', { worldId: W2 });
  const lakeId = lake.photos[0].id;
  const favorite = await callTool(port, 'set_photo_favorite', { photoIds: [lakeId], isFavorite: true });
  assert.deepEqual(favorite.photos, [{ id: lakeId, isFavorite: true }]);
  assert.equal((await callTool(port, 'get_library_summary')).favoriteCount, 2);

  const memo = await callTool(port, 'set_photo_memo', { photoId: found.photos[0].id, memoText: 'new memo' });
  assert.equal(memo.previousMemo, 'meet up');
  assert.equal(memo.memo, 'new memo');

  const labels = await callTool(port, 'update_photo_labels', { photoId: lakeId, add: ['SMOKE LABEL', 'lake'] });
  assert.deepEqual(labels.labels.sort(), ['lake', 'smoke label']);
  const removed = await callTool(port, 'update_photo_labels', { photoId: lakeId, remove: ['Lake'] });
  assert.deepEqual(removed.labels, ['smoke label']);
  const db = new Database(path.join(DATA_DIR, 'app.sqlite'), { readonly: true, fileMustExist: true });
  try {
    const tag = db.prepare("SELECT name, color_hex FROM tags WHERE normalized_name = 'smoke label'").get();
    assert.deepEqual(tag, { name: 'smoke label', color_hex: '#14B8A6' }, 'an existing label keeps its name and color');
    // World names, authors, and descriptions stay as they were after every write.
    assert.deepEqual(
      db.prepare('SELECT world_name, world_name_manual FROM photos ORDER BY id').all(),
      [
        { world_name: 'Smoke Cafe', world_name_manual: null },
        { world_name: 'Smoke Cafe', world_name_manual: null },
        { world_name: 'Smoke Lake', world_name_manual: null },
      ],
      'writes must not touch world names'
    );
    assert.deepEqual(
      db.prepare('SELECT world_name_official, author_name, world_description FROM world_metadata_cache WHERE world_id = ?').get(W1),
      { world_name_official: 'Smoke Cafe Official', author_name: 'Smoke Author', world_description: 'A test world' },
      'writes must not touch world metadata'
    );
  } finally {
    db.close();
  }

  const missing = await rpc(port, 'tools/call', { name: 'set_photo_favorite', arguments: { photoIds: [lakeId, 99999], isFavorite: false } });
  assert.equal(missing.isError, true);
  assert.equal((await callTool(port, 'get_photo', { photoId: lakeId })).isFavorite, true, 'nothing changes when an ID is missing');

  finish(0);
}

main().catch((error) => finish(1, error));
