'use strict';

// Pure filters and summaries for the MCP tools. Every function takes the
// photo records built by the main process (see buildMcpLibrarySnapshot in
// index.js) and returns plain JSON. Nothing here touches the database,
// Electron, or the file system, so the unit tests can pass literal arrays.
//
// Photo record shape:
//   { id, takenAt, groupDate, worldId, worldName, worldUrl,
//     isFavorite, labels: [name], memo, width, height, orientation }
// Images, file paths, file names, and print notes (text another player may
// have written on a VRChat print) are never part of a record, so no tool can
// return them.
// getWorldInfo(worldId) returns
//   { officialName, authorName, authorId, description, tags, releaseStatus }
// or null.

const { normalizeSearchQuery, comparePhotos } = require('./photo-list-query');

const MEMO_PREVIEW_LENGTH = 200;
const NO_WORLD_KEY = 'none:';

function normalizeText(value) {
  return typeof value === 'string' ? normalizeSearchQuery(value) : '';
}

function textIncludes(fields, needle) {
  if (!needle) {
    return true;
  }

  return fields.some((field) => normalizeText(field).includes(needle));
}

function isInDateRange(photo, dateFrom, dateTo) {
  const date = photo.groupDate || '';

  if (dateFrom && (!date || date < dateFrom)) {
    return false;
  }

  if (dateTo && (!date || date > dateTo)) {
    return false;
  }

  return true;
}

function getWorldKey(photo) {
  if (photo.worldId) {
    return `id:${photo.worldId}`;
  }

  return photo.worldName ? `name:${photo.worldName}` : NO_WORLD_KEY;
}

function updateDateBounds(target, date) {
  if (!date) {
    return;
  }

  if (!target.firstDate || date < target.firstDate) {
    target.firstDate = date;
  }

  if (!target.latestDate || date > target.latestDate) {
    target.latestDate = date;
  }
}

function paginate(items, offset, limit) {
  return items.slice(offset, offset + limit);
}

function countBy(values) {
  const counts = new Map();

  for (const value of values) {
    counts.set(value, (counts.get(value) || 0) + 1);
  }

  return counts;
}

function summarizeLibrary(photos) {
  const bounds = { firstDate: null, latestDate: null };
  const worldKeys = new Set();
  let favoriteCount = 0;
  let photosWithoutWorld = 0;

  for (const photo of photos) {
    updateDateBounds(bounds, photo.groupDate);

    const worldKey = getWorldKey(photo);

    if (worldKey === NO_WORLD_KEY) {
      photosWithoutWorld += 1;
    } else {
      worldKeys.add(worldKey);
    }

    if (photo.isFavorite) {
      favoriteCount += 1;
    }
  }

  const yearCounts = countBy(
    photos.map((photo) => (photo.groupDate || '').slice(0, 4)).filter(Boolean)
  );
  const labelCounts = countBy(photos.flatMap((photo) => photo.labels));

  return {
    photoCount: photos.length,
    worldCount: worldKeys.size,
    favoriteCount,
    photosWithoutWorld,
    firstDate: bounds.firstDate,
    latestDate: bounds.latestDate,
    photosByYear: [...yearCounts.entries()]
      .sort(([left], [right]) => (left < right ? -1 : 1))
      .map(([year, count]) => ({ year: Number(year), count })),
    labels: [...labelCounts.entries()]
      .sort(([left], [right]) => left.localeCompare(right, 'ja'))
      .map(([name, count]) => ({ name, photoCount: count })),
  };
}

function listWorlds(photos, options = {}, getWorldInfo = () => null) {
  const {
    query = '',
    dateFrom = null,
    dateTo = null,
    sort = 'count',
    limit = 50,
    offset = 0,
  } = options;
  const worlds = new Map();

  for (const photo of photos) {
    if (!isInDateRange(photo, dateFrom, dateTo)) {
      continue;
    }

    const worldKey = getWorldKey(photo);

    if (worldKey === NO_WORLD_KEY) {
      continue;
    }

    let world = worlds.get(worldKey);

    if (!world) {
      world = {
        worldId: photo.worldId || null,
        worldName: photo.worldName || null,
        photoCount: 0,
        days: new Set(),
        firstDate: null,
        latestDate: null,
      };
      worlds.set(worldKey, world);
    }

    world.photoCount += 1;

    if (!world.worldName && photo.worldName) {
      world.worldName = photo.worldName;
    }

    if (photo.groupDate) {
      world.days.add(photo.groupDate);
    }

    updateDateBounds(world, photo.groupDate);
  }

  const needle = normalizeText(query);
  const entries = [...worlds.values()]
    .map((world) => {
      const info = world.worldId ? getWorldInfo(world.worldId) : null;

      return {
        worldId: world.worldId,
        worldName: world.worldName || info?.officialName || null,
        authorName: info?.authorName || null,
        photoCount: world.photoCount,
        dayCount: world.days.size,
        firstDate: world.firstDate,
        latestDate: world.latestDate,
      };
    })
    .filter((world) =>
      textIncludes([world.worldName, world.worldId, world.authorName], needle)
    );

  entries.sort((left, right) => {
    const nameOrder = (left.worldName || '').localeCompare(
      right.worldName || '',
      'ja'
    );

    if (sort === 'name') {
      return nameOrder;
    }

    if (sort === 'date') {
      const leftDate = left.latestDate || '';
      const rightDate = right.latestDate || '';

      if (leftDate !== rightDate) {
        return leftDate < rightDate ? 1 : -1;
      }

      return nameOrder;
    }

    return right.photoCount - left.photoCount || nameOrder;
  });

  return {
    total: entries.length,
    offset,
    worlds: paginate(entries, offset, limit),
  };
}

function toPhotoListItem(photo) {
  const memo = photo.memo || '';

  return {
    id: photo.id,
    takenAt: photo.takenAt || null,
    worldId: photo.worldId || null,
    worldName: photo.worldName || null,
    isFavorite: Boolean(photo.isFavorite),
    labels: photo.labels,
    memo:
      memo.length > MEMO_PREVIEW_LENGTH
        ? `${memo.slice(0, MEMO_PREVIEW_LENGTH)}...`
        : memo,
    width: photo.width || null,
    height: photo.height || null,
  };
}

function searchPhotos(photos, options = {}) {
  const {
    query = '',
    worldId = null,
    dateFrom = null,
    dateTo = null,
    favorite = null,
    labels = [],
    hasMemo = null,
    orientation = null,
    sort = 'newest',
    limit = 50,
    offset = 0,
  } = options;
  const needle = normalizeText(query);
  const requiredLabels = labels.map(normalizeText).filter(Boolean);

  const matched = photos.filter((photo) => {
    if (worldId && photo.worldId !== worldId) {
      return false;
    }

    if (!isInDateRange(photo, dateFrom, dateTo)) {
      return false;
    }

    if (favorite !== null && Boolean(photo.isFavorite) !== favorite) {
      return false;
    }

    if (hasMemo !== null && Boolean(photo.memo) !== hasMemo) {
      return false;
    }

    if (orientation && photo.orientation !== orientation) {
      return false;
    }

    if (requiredLabels.length > 0) {
      const photoLabels = new Set(photo.labels.map(normalizeText));

      if (!requiredLabels.every((label) => photoLabels.has(label))) {
        return false;
      }
    }

    return textIncludes(
      [photo.worldName, photo.worldId, photo.memo, ...photo.labels],
      needle
    );
  });

  matched.sort((left, right) =>
    comparePhotos(left, right, sort === 'oldest' ? 'asc' : 'desc')
  );

  return {
    total: matched.length,
    offset,
    photos: paginate(matched, offset, limit).map(toPhotoListItem),
  };
}

function toWorldInfoFields(info) {
  return {
    officialName: info?.officialName || null,
    authorName: info?.authorName || null,
    description: info?.description || null,
    tags: Array.isArray(info?.tags) ? info.tags : [],
  };
}

function getPhoto(photos, photoId, getWorldInfo = () => null) {
  const photo = photos.find((candidate) => candidate.id === photoId);

  if (!photo) {
    return null;
  }

  const info = photo.worldId ? getWorldInfo(photo.worldId) : null;

  return {
    ...toPhotoListItem(photo),
    memo: photo.memo || '',
    groupDate: photo.groupDate || null,
    orientation: photo.orientation || null,
    worldUrl: photo.worldUrl || null,
    world: photo.worldId ? toWorldInfoFields(info) : null,
  };
}

function getWorld(photos, worldId, getWorldInfo = () => null) {
  const worldPhotos = photos.filter((photo) => photo.worldId === worldId);
  const info = getWorldInfo(worldId);

  if (worldPhotos.length === 0 && !info) {
    return null;
  }

  const bounds = { firstDate: null, latestDate: null };

  for (const photo of worldPhotos) {
    updateDateBounds(bounds, photo.groupDate);
  }

  const monthCounts = countBy(
    worldPhotos
      .map((photo) => (photo.groupDate || '').slice(0, 7))
      .filter(Boolean)
  );
  const namedPhoto = worldPhotos.find((photo) => photo.worldName);

  return {
    worldId,
    worldName: namedPhoto?.worldName || info?.officialName || null,
    ...toWorldInfoFields(info),
    worldUrl: `https://vrchat.com/home/world/${worldId}`,
    photoCount: worldPhotos.length,
    favoriteCount: worldPhotos.filter((photo) => photo.isFavorite).length,
    firstDate: bounds.firstDate,
    latestDate: bounds.latestDate,
    photosByMonth: [...monthCounts.entries()]
      .sort(([left], [right]) => (left < right ? -1 : 1))
      .map(([month, count]) => ({ month, count })),
  };
}

module.exports = {
  MEMO_PREVIEW_LENGTH,
  summarizeLibrary,
  listWorlds,
  searchPhotos,
  getPhoto,
  getWorld,
};
