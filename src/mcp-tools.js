'use strict';

// Tool definitions for the WorldShot Log MCP server. Names, descriptions
// and error messages are English on purpose: they are read by the AI, not
// shown in the app. Photo images and file paths are never returned.

const { McpToolInputError } = require('./mcp-protocol');
const query = require('./mcp-library-query');

const DEFAULT_LIMIT = 50;
const MAX_LIMIT = 200;
const DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;
const WORLD_ID_PATTERN = /^wrld_[0-9a-f-]+$/i;

const dateSchema = {
  type: 'string',
  pattern: '^\\d{4}-\\d{2}-\\d{2}$',
};
const pagingProperties = {
  limit: {
    type: 'integer',
    minimum: 1,
    maximum: MAX_LIMIT,
    description: `Maximum items to return (default ${DEFAULT_LIMIT}).`,
  },
  offset: {
    type: 'integer',
    minimum: 0,
    description: 'Items to skip, for paging (default 0).',
  },
};
const READ_ONLY_ANNOTATIONS = Object.freeze({
  readOnlyHint: true,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: false,
});

function fail(message) {
  throw new McpToolInputError(message);
}

function readArguments(args) {
  if (args === undefined || args === null) {
    return {};
  }

  if (typeof args !== 'object' || Array.isArray(args)) {
    fail('Arguments must be an object.');
  }

  return args;
}

function optionalString(args, key) {
  const value = args[key];

  if (value === undefined || value === null) {
    return '';
  }

  if (typeof value !== 'string') {
    fail(`${key} must be a string.`);
  }

  return value.trim();
}

function optionalDate(args, key) {
  const value = optionalString(args, key);

  if (!value) {
    return null;
  }

  if (!DATE_PATTERN.test(value)) {
    fail(`${key} must be a date in YYYY-MM-DD format.`);
  }

  return value;
}

function optionalBoolean(args, key) {
  const value = args[key];

  if (value === undefined || value === null) {
    return null;
  }

  if (typeof value !== 'boolean') {
    fail(`${key} must be true or false.`);
  }

  return value;
}

function optionalEnum(args, key, allowed, fallback) {
  const value = args[key];

  if (value === undefined || value === null) {
    return fallback;
  }

  if (!allowed.includes(value)) {
    fail(`${key} must be one of: ${allowed.join(', ')}.`);
  }

  return value;
}

function integerInRange(args, key, { min, max, fallback }) {
  const value = args[key];

  if (value === undefined || value === null) {
    return fallback;
  }

  if (!Number.isInteger(value) || value < min || (max !== undefined && value > max)) {
    fail(
      max === undefined
        ? `${key} must be an integer of at least ${min}.`
        : `${key} must be an integer from ${min} to ${max}.`
    );
  }

  return value;
}

function readPaging(args) {
  return {
    limit: integerInRange(args, 'limit', { min: 1, max: MAX_LIMIT, fallback: DEFAULT_LIMIT }),
    offset: integerInRange(args, 'offset', { min: 0, fallback: 0 }),
  };
}

function readDateRange(args) {
  const dateFrom = optionalDate(args, 'dateFrom');
  const dateTo = optionalDate(args, 'dateTo');

  if (dateFrom && dateTo && dateFrom > dateTo) {
    fail('dateFrom must not be after dateTo.');
  }

  return { dateFrom, dateTo };
}

function optionalStringArray(args, key, maxItems) {
  const value = args[key];

  if (value === undefined || value === null) {
    return [];
  }

  if (
    !Array.isArray(value) ||
    value.length > maxItems ||
    value.some((item) => typeof item !== 'string')
  ) {
    fail(`${key} must be an array of up to ${maxItems} strings.`);
  }

  return value.map((item) => item.trim()).filter(Boolean);
}

function requiredWorldId(args) {
  const worldId = optionalString(args, 'worldId');

  if (!WORLD_ID_PATTERN.test(worldId)) {
    fail('worldId must be a VRChat world ID such as wrld_0123abcd-....');
  }

  return worldId;
}

function requiredPhotoId(args) {
  const photoId = args.photoId;

  if (!Number.isInteger(photoId) || photoId < 1) {
    fail('photoId must be a positive integer from search_photos.');
  }

  return photoId;
}

const MAX_FAVORITE_PHOTOS = 100;
const MAX_MEMO_LENGTH = 10000;
const MAX_LABEL_CHANGES = 20;
const MAX_LABEL_LENGTH = 100;

function readLabelChanges(args, key) {
  const labels = optionalStringArray(args, key, MAX_LABEL_CHANGES);

  if (labels.some((label) => label.length > MAX_LABEL_LENGTH)) {
    fail(`Each label in ${key} must be at most ${MAX_LABEL_LENGTH} characters.`);
  }

  return labels;
}

// Changes allowed only while "allow changes" is on in the app settings. They
// never delete photos, and they only touch favorites, memos and labels.
function createWriteDefinitions(writer) {
  return [
    {
      name: 'set_photo_favorite',
      description:
        'Mark or unmark photos as favorites. Use photo IDs from search_photos. The app shows the change at once.',
      inputSchema: {
        type: 'object',
        properties: {
          photoIds: {
            type: 'array',
            items: { type: 'integer', minimum: 1 },
            minItems: 1,
            maxItems: MAX_FAVORITE_PHOTOS,
          },
          isFavorite: { type: 'boolean' },
        },
        required: ['photoIds', 'isFavorite'],
        additionalProperties: false,
      },
      annotations: {
        title: 'Set favorite',
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
      run: (args) => {
        const photoIds = args.photoIds;

        if (
          !Array.isArray(photoIds) ||
          photoIds.length === 0 ||
          photoIds.length > MAX_FAVORITE_PHOTOS ||
          photoIds.some((id) => !Number.isInteger(id) || id < 1)
        ) {
          fail(`photoIds must be 1 to ${MAX_FAVORITE_PHOTOS} positive integers.`);
        }

        const isFavorite = optionalBoolean(args, 'isFavorite');

        if (isFavorite === null) {
          fail('isFavorite must be true or false.');
        }

        return writer.setFavorite([...new Set(photoIds)], isFavorite);
      },
    },
    {
      name: 'set_photo_memo',
      description:
        'Replace the memo of one photo. An empty memoText clears it. Returns previousMemo so the change can be undone. Read the current memo with get_photo first and keep what the user wrote unless they asked to replace it.',
      inputSchema: {
        type: 'object',
        properties: {
          photoId: { type: 'integer', minimum: 1 },
          memoText: { type: 'string', maxLength: MAX_MEMO_LENGTH },
        },
        required: ['photoId', 'memoText'],
        additionalProperties: false,
      },
      annotations: {
        title: 'Set memo',
        readOnlyHint: false,
        destructiveHint: true,
        idempotentHint: true,
        openWorldHint: false,
      },
      run: (args) => {
        const photoId = requiredPhotoId(args);

        if (typeof args.memoText !== 'string') {
          fail('memoText must be a string.');
        }

        if (args.memoText.length > MAX_MEMO_LENGTH) {
          fail(`memoText must be at most ${MAX_MEMO_LENGTH} characters.`);
        }

        return writer.setMemo(photoId, args.memoText);
      },
    },
    {
      name: 'update_photo_labels',
      description:
        'Add or remove labels on one photo. Labels not named are kept. A new label name creates the label; an existing one keeps its color. Matching ignores case.',
      inputSchema: {
        type: 'object',
        properties: {
          photoId: { type: 'integer', minimum: 1 },
          add: { type: 'array', items: { type: 'string' }, maxItems: MAX_LABEL_CHANGES },
          remove: { type: 'array', items: { type: 'string' }, maxItems: MAX_LABEL_CHANGES },
        },
        required: ['photoId'],
        additionalProperties: false,
      },
      annotations: {
        title: 'Update labels',
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
      run: (args) => {
        const photoId = requiredPhotoId(args);
        const add = readLabelChanges(args, 'add');
        const remove = readLabelChanges(args, 'remove');

        if (add.length === 0 && remove.length === 0) {
          fail('Give at least one label in add or remove.');
        }

        return writer.updateLabels(photoId, add, remove);
      },
    },
  ];
}

// getLibrary() returns { photos, getWorldInfo } for the current database,
// or throws McpToolInputError while the app cannot read it (for example
// during a restore). writer is optional; its tools are listed and callable
// only while writer.isAllowed() is true.
function createMcpTools({ getLibrary, writer = null }) {
  const definitions = [
    {
      name: 'get_library_summary',
      description:
        'Overview of the WorldShot Log photo library of VRChat screenshots: total photos, number of worlds, favorites, first and latest photo dates, photos per year, and the labels in use. Call this first to learn the date range and label names.',
      inputSchema: { type: 'object', properties: {}, additionalProperties: false },
      annotations: { title: 'Library summary', ...READ_ONLY_ANNOTATIONS },
      run: () => query.summarizeLibrary(getLibrary().photos),
    },
    {
      name: 'list_worlds',
      description:
        'List the VRChat worlds that have photos, with photo counts, the number of distinct days photos were taken, first and latest photo dates, and the world author. Counts are photos, not visits: the app does not record visits. With dateFrom/dateTo only photos in that range are counted. query matches world name, world ID, or author name (case and full/half width insensitive).',
      inputSchema: {
        type: 'object',
        properties: {
          query: { type: 'string', description: 'Text to match in world name, world ID, or author name.' },
          dateFrom: { ...dateSchema, description: 'First photo date to include (YYYY-MM-DD).' },
          dateTo: { ...dateSchema, description: 'Last photo date to include (YYYY-MM-DD).' },
          sort: {
            type: 'string',
            enum: ['count', 'name', 'date'],
            description: 'count: most photos first (default). name: by world name. date: latest photo first.',
          },
          ...pagingProperties,
        },
        additionalProperties: false,
      },
      annotations: { title: 'List worlds', ...READ_ONLY_ANNOTATIONS },
      run: (args) => {
        const library = getLibrary();
        return query.listWorlds(
          library.photos,
          {
            query: optionalString(args, 'query'),
            ...readDateRange(args),
            sort: optionalEnum(args, 'sort', ['count', 'name', 'date'], 'count'),
            ...readPaging(args),
          },
          library.getWorldInfo
        );
      },
    },
    {
      name: 'search_photos',
      description:
        'Search photos. All filters are combined. query matches world name, world ID, memo, and labels (case and full/half width insensitive). labels requires every listed label. Returns photo IDs for get_photo, dates, world, favorite state, labels, and the first 200 characters of the memo. Images, file names, and file locations are not available.',
      inputSchema: {
        type: 'object',
        properties: {
          query: { type: 'string', description: 'Text to match.' },
          worldId: { type: 'string', description: 'Only photos from this world (wrld_...).' },
          dateFrom: { ...dateSchema, description: 'First photo date to include (YYYY-MM-DD).' },
          dateTo: { ...dateSchema, description: 'Last photo date to include (YYYY-MM-DD).' },
          favorite: { type: 'boolean', description: 'true: favorites only. false: non-favorites only.' },
          labels: {
            type: 'array',
            items: { type: 'string' },
            maxItems: 20,
            description: 'Label names; a photo must have all of them.',
          },
          hasMemo: { type: 'boolean', description: 'true: photos with a memo. false: photos without one.' },
          orientation: { type: 'string', enum: ['landscape', 'portrait', 'square'] },
          sort: { type: 'string', enum: ['newest', 'oldest'], description: 'Default newest.' },
          ...pagingProperties,
        },
        additionalProperties: false,
      },
      annotations: { title: 'Search photos', ...READ_ONLY_ANNOTATIONS },
      run: (args) => {
        const worldId = optionalString(args, 'worldId');

        if (worldId && !WORLD_ID_PATTERN.test(worldId)) {
          fail('worldId must be a VRChat world ID such as wrld_0123abcd-....');
        }

        return query.searchPhotos(getLibrary().photos, {
          query: optionalString(args, 'query'),
          worldId: worldId || null,
          ...readDateRange(args),
          favorite: optionalBoolean(args, 'favorite'),
          labels: optionalStringArray(args, 'labels', 20),
          hasMemo: optionalBoolean(args, 'hasMemo'),
          orientation: optionalEnum(args, 'orientation', ['landscape', 'portrait', 'square'], null),
          sort: optionalEnum(args, 'sort', ['newest', 'oldest'], 'newest'),
          ...readPaging(args),
        });
      },
    },
    {
      name: 'get_photo',
      description:
        'Details of one photo by the ID from search_photos: full memo, world URL, and the world author, description, and tags. Images, file names, file locations, and print notes are not available.',
      inputSchema: {
        type: 'object',
        properties: { photoId: { type: 'integer', minimum: 1 } },
        required: ['photoId'],
        additionalProperties: false,
      },
      annotations: { title: 'Get photo', ...READ_ONLY_ANNOTATIONS },
      run: (args) => {
        const library = getLibrary();
        const photo = query.getPhoto(library.photos, requiredPhotoId(args), library.getWorldInfo);
        return photo || fail('No photo has that photoId.');
      },
    },
    {
      name: 'get_world',
      description:
        'Details of one world by world ID (wrld_...): official name, author, description, tags, URL, photo and favorite counts, first and latest photo dates, and photos per month.',
      inputSchema: {
        type: 'object',
        properties: { worldId: { type: 'string' } },
        required: ['worldId'],
        additionalProperties: false,
      },
      annotations: { title: 'Get world', ...READ_ONLY_ANNOTATIONS },
      run: (args) => {
        const library = getLibrary();
        const world = query.getWorld(library.photos, requiredWorldId(args), library.getWorldInfo);
        return world || fail('No photos or saved information for that worldId.');
      },
    },
  ];
  const writeDefinitions = writer ? createWriteDefinitions(writer) : [];

  function getAvailableDefinitions() {
    return writer?.isAllowed()
      ? [...definitions, ...writeDefinitions]
      : definitions;
  }

  function list() {
    return getAvailableDefinitions().map(({ name, description, inputSchema, annotations }) => ({
      name,
      description,
      inputSchema,
      annotations,
    }));
  }

  async function call(name, rawArgs) {
    const definition = getAvailableDefinitions().find((tool) => tool.name === name);

    if (!definition) {
      fail(`Unknown tool: ${name}`);
    }

    return definition.run(readArguments(rawArgs));
  }

  return { list, call };
}

module.exports = {
  DEFAULT_LIMIT,
  MAX_LIMIT,
  MAX_MEMO_LENGTH,
  createMcpTools,
};
