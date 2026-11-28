// node --test で実行（Google Cloud や Notion には接続しない）
const test = require('node:test');
const assert = require('node:assert/strict');
const { createApp } = require('./app');

const UUID = '11111111-2222-3333-4444-555555555555';

function fakeStorage(stored = {}) {
  const signed = [];
  const deleted = [];
  return {
    signed,
    deleted,
    bucket: () => ({
      file: name => ({
        getSignedUrl: async opts => {
          signed.push({ name, opts });
          return [`https://signed.example/${name}`];
        },
        exists: async () => [name in stored],
        getMetadata: async () => [{ size: String(stored[name]) }],
        delete: async () => deleted.push(name),
      }),
    }),
  };
}

function fakeRes() {
  const res = { statusCode: 200, headers: {}, body: undefined };
  res.set = (k, v) => { res.headers[k] = v; return res; };
  res.status = code => { res.statusCode = code; return res; };
  res.json = body => { res.body = body; return res; };
  res.send = body => { res.body = body; return res; };
  return res;
}

async function call(app, path, body, origin = 'https://seisdiamantes-glitch.github.io') {
  const res = fakeRes();
  await app({ method: 'POST', path, body, headers: { origin } }, res);
  return res;
}

function makeApp(overrides = {}) {
  const notionCalls = [];
  const storage = overrides.storage || fakeStorage();
  const app = createApp({
    storage,
    bucketName: 'test-bucket',
    passcode: 'himitsu',
    notionToken: 'ntn_test',
    notionDatabaseId: 'db123',
    allowedOrigins: ['https://seisdiamantes-glitch.github.io'],
    now: () => new Date('2026-11-28T01:00:00Z'),
    randomId: () => UUID,
    fetchImpl: async (url, init) => {
      notionCalls.push({ url, body: JSON.parse(init.body) });
      return { ok: true, json: async () => ({ url: 'https://www.notion.so/page-1' }) };
    },
    ...overrides,
  });
  return { app, storage, notionCalls };
}

test('合言葉が違うと 401', async () => {
  const { app } = makeApp();
  const res = await call(app, '/sign', { passcode: 'x', files: [{ slot: 'photo1', type: 'image/jpeg', size: 10 }] });
  assert.equal(res.statusCode, 401);
});

test('写真2枚と動画1本の署名付きURLを発行する', async () => {
  const { app, storage } = makeApp();
  const res = await call(app, '/sign', {
    passcode: 'himitsu',
    files: [
      { slot: 'photo1', type: 'image/jpeg', size: 1000 },
      { slot: 'photo2', type: 'image/png', size: 1000 },
      { slot: 'video', type: 'video/mp4', size: 50 * 1024 * 1024 },
    ],
  });
  assert.equal(res.statusCode, 200);
  assert.equal(res.headers['Access-Control-Allow-Origin'], 'https://seisdiamantes-glitch.github.io');
  assert.equal(res.body.uploadId, UUID);
  assert.deepEqual(
    res.body.uploads.map(u => u.objectName),
    [
      `uploads/2026-11-28/${UUID}/photo1.jpg`,
      `uploads/2026-11-28/${UUID}/photo2.png`,
      `uploads/2026-11-28/${UUID}/video.mp4`,
    ],
  );
  assert.equal(storage.signed[2].opts.action, 'write');
  assert.equal(storage.signed[2].opts.contentType, 'video/mp4');
});

test('大きすぎる動画・違う形式・重複した枠は断る', async () => {
  const { app } = makeApp();
  const big = await call(app, '/sign', { passcode: 'himitsu', files: [{ slot: 'video', type: 'video/mp4', size: 301 * 1024 * 1024 }] });
  assert.equal(big.statusCode, 400);
  const wrong = await call(app, '/sign', { passcode: 'himitsu', files: [{ slot: 'photo1', type: 'video/mp4', size: 10 }] });
  assert.equal(wrong.statusCode, 400);
  const dup = await call(app, '/sign', {
    passcode: 'himitsu',
    files: [{ slot: 'photo1', type: 'image/jpeg', size: 10 }, { slot: 'photo1', type: 'image/jpeg', size: 10 }],
  });
  assert.equal(dup.statusCode, 400);
});

test('届いたファイルを確認して Notion に記録する', async () => {
  const photo = `uploads/2026-11-28/${UUID}/photo1.jpg`;
  const video = `uploads/2026-11-28/${UUID}/video.mp4`;
  const { app, notionCalls } = makeApp({ storage: fakeStorage({ [photo]: 1000, [video]: 2000 }) });
  const res = await call(app, '/complete', {
    passcode: 'himitsu',
    uploadId: UUID,
    park: '駐車場2',
    name: '山田',
    note: '精算機の前が冠水',
    objects: [{ objectName: video }, { objectName: photo }],
  });
  assert.equal(res.statusCode, 200);
  assert.equal(res.body.notionUrl, 'https://www.notion.so/page-1');
  assert.equal(notionCalls.length, 1);
  const page = notionCalls[0].body;
  assert.equal(page.parent.database_id, 'db123');
  assert.equal(page.properties.件名.title[0].text.content, '2026-11-28 10:00 駐車場2');
  assert.equal(page.properties.写真1.files[0].external.url, `https://storage.googleapis.com/test-bucket/${photo}`);
  assert.deepEqual(page.properties.写真2.files, []);
  assert.deepEqual(page.children.map(c => c.type), ['paragraph', 'image', 'video']);
});

test('届いていないファイルや別の受付番号のファイルは断る', async () => {
  const { app } = makeApp();
  const missing = await call(app, '/complete', {
    passcode: 'himitsu', uploadId: UUID, objects: [{ objectName: `uploads/2026-11-28/${UUID}/photo1.jpg` }],
  });
  assert.equal(missing.statusCode, 400);
  const other = await call(app, '/complete', {
    passcode: 'himitsu', uploadId: UUID, objects: [{ objectName: 'uploads/2026-11-28/99999999-2222-3333-4444-555555555555/photo1.jpg' }],
  });
  assert.equal(other.statusCode, 400);
});

test('Notion が失敗しても受付自体は成功として返す', async () => {
  const photo = `uploads/2026-11-28/${UUID}/photo1.jpg`;
  const { app } = makeApp({
    storage: fakeStorage({ [photo]: 1000 }),
    fetchImpl: async () => ({ ok: false, status: 400, json: async () => ({ message: 'bad' }) }),
  });
  const orig = console.error;
  console.error = () => {};
  const res = await call(app, '/complete', { passcode: 'himitsu', uploadId: UUID, objects: [{ objectName: photo }] });
  console.error = orig;
  assert.equal(res.statusCode, 200);
  assert.equal(res.body.notionUrl, null);
  assert.ok(res.body.notionError);
});

test('許可していないサイトには CORS ヘッダーを返さない', async () => {
  const { app } = makeApp();
  const res = fakeRes();
  await app({ method: 'OPTIONS', path: '/sign', headers: { origin: 'https://evil.example' } }, res);
  assert.equal(res.statusCode, 204);
  assert.equal(res.headers['Access-Control-Allow-Origin'], undefined);
});
