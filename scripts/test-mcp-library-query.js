'use strict';

const assert = require('node:assert/strict');
const { test } = require('node:test');
const query = require('../src/mcp-library-query');
const { createMcpTools } = require('../src/mcp-tools');

const W1 = 'wrld_11111111-1111-4111-8111-111111111111';
const W2 = 'wrld_22222222-2222-4222-8222-222222222222';

function photo(id, overrides = {}) {
  return {
    id,
    fileName: `VRChat_${id}.png`,
    takenAt: null,
    groupDate: null,
    worldId: null,
    worldName: null,
    worldUrl: null,
    isFavorite: false,
    labels: [],
    memo: '',
    printNote: '',
    width: 1920,
    height: 1080,
    orientation: 'landscape',
    ...overrides,
  };
}

const PHOTOS = [
  photo(1, { groupDate: '2026-01-05', takenAt: '2026/01/05 10:00:00', worldId: W1, worldName: 'Ｎｅｋｏ Cafe', isFavorite: true, labels: ['友達'], memo: 'みんなで集合' }),
  photo(2, { groupDate: '2026-01-05', takenAt: '2026/01/05 11:00:00', worldId: W1, worldName: 'Ｎｅｋｏ Cafe', labels: ['友達', '夜景'] }),
  photo(3, { groupDate: '2026-02-10', takenAt: '2026/02/10 09:00:00', worldId: W1, worldName: 'Ｎｅｋｏ Cafe', memo: 'x'.repeat(250) }),
  photo(4, { groupDate: '2025-12-31', takenAt: '2025/12/31 23:00:00', worldId: W2, worldName: null, orientation: 'portrait', width: 1080, height: 1920 }),
  photo(5, { groupDate: '2026-03-01', takenAt: '2026/03/01 08:00:00' }),
];

const WORLD_INFO = {
  [W1]: { officialName: 'Neko Cafe', authorName: 'Fictional Maker', description: 'A cafe', tags: ['cafe'] },
  [W2]: { officialName: 'Quiet Lake', authorName: '湖の人', description: '', tags: [] },
};
const getWorldInfo = (worldId) => WORLD_INFO[worldId] || null;

test('summarizeLibrary counts photos, worlds, favorites, years and labels', () => {
  const summary = query.summarizeLibrary(PHOTOS);
  assert.equal(summary.photoCount, 5);
  assert.equal(summary.worldCount, 2);
  assert.equal(summary.favoriteCount, 1);
  assert.equal(summary.photosWithoutWorld, 1);
  assert.equal(summary.firstDate, '2025-12-31');
  assert.equal(summary.latestDate, '2026-03-01');
  assert.deepEqual(summary.photosByYear, [{ year: 2025, count: 1 }, { year: 2026, count: 4 }]);
  assert.deepEqual(summary.labels.map((label) => [label.name, label.photoCount]).sort(), [['友達', 2], ['夜景', 1]].sort());
});

test('listWorlds counts days, falls back to the official name, and filters by period', () => {
  const all = query.listWorlds(PHOTOS, {}, getWorldInfo);
  assert.equal(all.total, 2);
  assert.deepEqual(all.worlds[0], {
    worldId: W1, worldName: 'Ｎｅｋｏ Cafe', authorName: 'Fictional Maker',
    photoCount: 3, dayCount: 2, firstDate: '2026-01-05', latestDate: '2026-02-10',
  });
  assert.equal(all.worlds[1].worldName, 'Quiet Lake');

  const january = query.listWorlds(PHOTOS, { dateFrom: '2026-01-01', dateTo: '2026-01-31' }, getWorldInfo);
  assert.equal(january.total, 1);
  assert.equal(january.worlds[0].photoCount, 2);

  const byDate = query.listWorlds(PHOTOS, { sort: 'date' }, getWorldInfo);
  assert.equal(byDate.worlds[0].worldId, W1);
});

test('listWorlds query ignores width and case, and matches the author', () => {
  assert.equal(query.listWorlds(PHOTOS, { query: 'neko' }, getWorldInfo).total, 1);
  assert.equal(query.listWorlds(PHOTOS, { query: '湖の人' }, getWorldInfo).worlds[0].worldId, W2);
});

test('searchPhotos combines filters, sorts, pages, and shortens memos', () => {
  const favorites = query.searchPhotos(PHOTOS, { favorite: true });
  assert.deepEqual(favorites.photos.map((item) => item.id), [1]);

  const bothLabels = query.searchPhotos(PHOTOS, { labels: ['友達', '夜景'] });
  assert.deepEqual(bothLabels.photos.map((item) => item.id), [2]);

  const newest = query.searchPhotos(PHOTOS, { worldId: W1 });
  assert.deepEqual(newest.photos.map((item) => item.id), [3, 2, 1]);
  assert.equal(newest.photos[0].memo.length, query.MEMO_PREVIEW_LENGTH + 3);

  const oldestPage = query.searchPhotos(PHOTOS, { sort: 'oldest', limit: 2, offset: 1 });
  assert.equal(oldestPage.total, 5);
  assert.deepEqual(oldestPage.photos.map((item) => item.id), [1, 2]);

  assert.deepEqual(query.searchPhotos(PHOTOS, { query: '集合' }).photos.map((item) => item.id), [1]);
  assert.deepEqual(query.searchPhotos(PHOTOS, { orientation: 'portrait' }).photos.map((item) => item.id), [4]);
  assert.deepEqual(query.searchPhotos(PHOTOS, { hasMemo: true }).photos.map((item) => item.id).sort(), [1, 3]);
  assert.equal(query.searchPhotos(PHOTOS, { dateFrom: '2026-02-01' }).total, 2);
});

test('photo results carry no file path, file name, or print note', () => {
  // Even if a record carried them, the results must not.
  const leaky = PHOTOS.map((item) => ({ ...item, filePath: 'C:/photos/x.png', printNote: 'note by someone' }));
  const hidden = ['filePath', 'fileName', 'printNote'];
  for (const item of query.searchPhotos(leaky, {}).photos) {
    for (const key of hidden) assert.equal(key in item, false, key);
  }
  const detail = query.getPhoto(leaky, 1, getWorldInfo);
  for (const key of hidden) assert.equal(key in detail, false, key);
  assert.equal(query.searchPhotos(leaky, { query: 'VRChat_1' }).total, 0, 'file names are not searchable');
  assert.equal(query.searchPhotos(leaky, { query: 'note by someone' }).total, 0, 'print notes are not searchable');
});

test('getPhoto and getWorld return details or null', () => {
  const detail = query.getPhoto(PHOTOS, 3, getWorldInfo);
  assert.equal(detail.memo.length, 250);
  assert.equal(detail.world.authorName, 'Fictional Maker');
  assert.equal(query.getPhoto(PHOTOS, 999, getWorldInfo), null);

  const world = query.getWorld(PHOTOS, W1, getWorldInfo);
  assert.equal(world.photoCount, 3);
  assert.equal(world.favoriteCount, 1);
  assert.deepEqual(world.photosByMonth, [{ month: '2026-01', count: 2 }, { month: '2026-02', count: 1 }]);
  assert.equal(world.worldUrl, `https://vrchat.com/home/world/${W1}`);
  assert.equal(query.getWorld(PHOTOS, 'wrld_99999999-9999-4999-8999-999999999999', getWorldInfo), null);
});

test('tools validate arguments and report readable errors', async () => {
  const tools = createMcpTools({ getLibrary: () => ({ photos: PHOTOS, getWorldInfo }) });
  assert.deepEqual(tools.list().map((tool) => tool.name),
    ['get_library_summary', 'list_worlds', 'search_photos', 'get_photo', 'get_world']);
  for (const tool of tools.list()) {
    assert.equal(tool.annotations.readOnlyHint, true);
  }

  assert.equal((await tools.call('list_worlds', { limit: 1 })).worlds.length, 1);
  await assert.rejects(tools.call('list_worlds', { limit: 500 }), /limit must be an integer from 1 to 200/);
  await assert.rejects(tools.call('search_photos', { dateFrom: '2026/01/01' }), /YYYY-MM-DD/);
  await assert.rejects(tools.call('search_photos', { dateFrom: '2026-02-01', dateTo: '2026-01-01' }), /after dateTo/);
  await assert.rejects(tools.call('search_photos', { favorite: 'yes' }), /true or false/);
  await assert.rejects(tools.call('get_photo', { photoId: '1' }), /positive integer/);
  await assert.rejects(tools.call('get_photo', { photoId: 999 }), /No photo/);
  await assert.rejects(tools.call('get_world', { worldId: 'Neko Cafe' }), /VRChat world ID/);
  await assert.rejects(tools.call('get_library_summary', []), /must be an object/);
  assert.equal((await tools.call('get_world', { worldId: W2 })).worldName, 'Quiet Lake');
});

test('write tools appear and run only while changes are allowed', async () => {
  let allowed = false;
  const calls = [];
  const writer = {
    isAllowed: () => allowed,
    setFavorite: (photoIds, isFavorite) => { calls.push(['favorite', photoIds, isFavorite]); return { ok: true }; },
    setMemo: (photoId, memoText) => { calls.push(['memo', photoId, memoText]); return { ok: true }; },
    updateLabels: (photoId, add, remove) => { calls.push(['labels', photoId, add, remove]); return { ok: true }; },
  };
  const tools = createMcpTools({ getLibrary: () => ({ photos: PHOTOS, getWorldInfo }), writer });
  const writeNames = ['set_photo_favorite', 'set_photo_memo', 'update_photo_labels'];

  assert.equal(tools.list().some((tool) => writeNames.includes(tool.name)), false);
  await assert.rejects(tools.call('set_photo_favorite', { photoIds: [1], isFavorite: true }), /Unknown tool/);
  assert.equal(calls.length, 0);

  allowed = true;
  const listed = tools.list();
  assert.deepEqual(listed.slice(-3).map((tool) => tool.name), writeNames);
  // No tool can change world names, authors, or descriptions.
  for (const tool of listed.slice(-3)) {
    const fields = Object.keys(tool.inputSchema.properties);
    for (const field of fields) {
      assert.equal(/world|author|description/i.test(field), false, `${tool.name}.${field}`);
    }
  }
  assert.equal(listed.find((tool) => tool.name === 'set_photo_memo').annotations.destructiveHint, true);

  await tools.call('set_photo_favorite', { photoIds: [1, 1, 2], isFavorite: false });
  await tools.call('set_photo_memo', { photoId: 3, memoText: '' });
  await tools.call('update_photo_labels', { photoId: 2, add: [' 新しい '], remove: ['夜景'] });
  assert.deepEqual(calls, [
    ['favorite', [1, 2], false],
    ['memo', 3, ''],
    ['labels', 2, ['新しい'], ['夜景']],
  ]);

  await assert.rejects(tools.call('set_photo_favorite', { photoIds: [], isFavorite: true }), /1 to 100/);
  await assert.rejects(tools.call('set_photo_favorite', { photoIds: [1] }), /true or false/);
  await assert.rejects(tools.call('set_photo_memo', { photoId: 1 }), /memoText must be a string/);
  await assert.rejects(tools.call('set_photo_memo', { photoId: 1, memoText: 'x'.repeat(10001) }), /at most 10000/);
  await assert.rejects(tools.call('update_photo_labels', { photoId: 1 }), /at least one label/);
  await assert.rejects(tools.call('update_photo_labels', { photoId: 1, add: ['x'.repeat(101)] }), /at most 100/);
  assert.equal(calls.length, 3);
});
