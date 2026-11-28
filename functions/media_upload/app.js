// =============================================
// 緊急ポータル 写真・動画の受付（本体ロジック）
//
// 流れ:
//   1. POST /sign     … 合言葉を確認し、GCS へ直接アップロードするための
//                        署名付きURL（15分だけ有効）を発行する
//   2. （スマホが GCS へ直接 PUT する）
//   3. POST /complete … ファイルが GCS に届いたことを確認し、
//                        Notion のデータベースに 1 件追加する
//
// 設定は index.js が環境変数から読み込んで createApp() に渡す。
// =============================================

const crypto = require('node:crypto');

const MB = 1024 * 1024;

// 受け付けるファイルの枠（写真2枚・動画1本）
const SLOTS = {
  photo1: { kind: 'image', label: '写真1' },
  photo2: { kind: 'image', label: '写真2' },
  video: { kind: 'video', label: '動画' },
};

const EXT_BY_TYPE = {
  'image/jpeg': 'jpg',
  'image/png': 'png',
  'image/heic': 'heic',
  'image/heif': 'heif',
  'image/webp': 'webp',
  'video/mp4': 'mp4',
  'video/quicktime': 'mov',
};

const SIGNED_URL_MINUTES = 15;
const TEXT_LIMIT = 500;

class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function sha256(text) {
  return crypto.createHash('sha256').update(String(text)).digest();
}

function passcodeMatches(given, expected) {
  if (!expected) return false;
  return crypto.timingSafeEqual(sha256(given || ''), sha256(expected));
}

function cleanText(value) {
  return String(value || '').trim().slice(0, TEXT_LIMIT);
}

function tokyoDate(now) {
  // YYYY-MM-DD（日本時間）
  return new Date(now.getTime() + 9 * 3600 * 1000).toISOString().slice(0, 10);
}

function createApp(config) {
  const {
    storage,
    bucketName,
    passcode,
    notionToken,
    notionDatabaseId,
    allowedOrigins = [],
    maxImageBytes = 20 * MB,
    maxVideoBytes = 300 * MB,
    fetchImpl = fetch,
    now = () => new Date(),
    randomId = () => crypto.randomUUID(),
  } = config;

  const bucket = storage.bucket(bucketName);
  const maxBytesFor = kind => (kind === 'image' ? maxImageBytes : maxVideoBytes);
  const publicUrl = objectName =>
    `https://storage.googleapis.com/${bucketName}/${objectName.split('/').map(encodeURIComponent).join('/')}`;

  function checkPasscode(body) {
    if (!passcodeMatches(body.passcode, passcode)) {
      throw new HttpError(401, '合言葉が違います');
    }
  }

  // ---------- 1. 署名付きURLの発行 ----------
  async function sign(body) {
    checkPasscode(body);
    const files = Array.isArray(body.files) ? body.files : [];
    if (files.length === 0) throw new HttpError(400, 'ファイルが選ばれていません');

    const seen = new Set();
    const uploadId = randomId();
    const prefix = `uploads/${tokyoDate(now())}/${uploadId}/`;
    const expires = now().getTime() + SIGNED_URL_MINUTES * 60 * 1000;

    const uploads = [];
    for (const f of files) {
      const slot = SLOTS[f.slot];
      if (!slot || seen.has(f.slot)) throw new HttpError(400, 'ファイルの枠が正しくありません');
      seen.add(f.slot);

      const type = String(f.type || '').toLowerCase();
      const ext = EXT_BY_TYPE[type];
      if (!ext || !type.startsWith(slot.kind + '/')) {
        throw new HttpError(400, `${slot.label}の形式（${type || '不明'}）は送れません`);
      }
      const size = Number(f.size);
      const max = maxBytesFor(slot.kind);
      if (!Number.isFinite(size) || size <= 0 || size > max) {
        throw new HttpError(400, `${slot.label}が大きすぎます（上限 ${Math.round(max / MB)}MB）`);
      }

      const objectName = `${prefix}${f.slot}.${ext}`;
      const headers = {
        'Content-Type': type,
        'x-goog-content-length-range': `0,${max}`,
      };
      const [url] = await bucket.file(objectName).getSignedUrl({
        version: 'v4',
        action: 'write',
        expires,
        contentType: type,
        extensionHeaders: { 'x-goog-content-length-range': headers['x-goog-content-length-range'] },
      });
      uploads.push({ slot: f.slot, objectName, url, headers });
    }
    return { uploadId, uploads };
  }

  // ---------- 3. 届いたファイルの確認と Notion への記録 ----------
  async function complete(body) {
    checkPasscode(body);
    const uploadId = String(body.uploadId || '');
    if (!/^[0-9a-f-]{36}$/i.test(uploadId)) throw new HttpError(400, '受付番号が正しくありません');

    const objects = Array.isArray(body.objects) ? body.objects : [];
    if (objects.length === 0) throw new HttpError(400, 'ファイルがありません');

    const pattern = new RegExp(`^uploads/\\d{4}-\\d{2}-\\d{2}/${uploadId}/(photo1|photo2|video)\\.[a-z0-9]+$`);
    const media = [];
    const seen = new Set();
    for (const o of objects) {
      const objectName = String(o.objectName || '');
      const m = objectName.match(pattern);
      if (!m || seen.has(m[1])) throw new HttpError(400, 'ファイル名が正しくありません');
      seen.add(m[1]);

      const file = bucket.file(objectName);
      const [exists] = await file.exists();
      if (!exists) throw new HttpError(400, `${SLOTS[m[1]].label}がまだ届いていません`);
      const [meta] = await file.getMetadata();
      if (Number(meta.size) > maxBytesFor(SLOTS[m[1]].kind)) {
        await file.delete({ ignoreNotFound: true });
        throw new HttpError(400, `${SLOTS[m[1]].label}が大きすぎます`);
      }
      media.push({ slot: m[1], objectName, url: publicUrl(objectName) });
    }
    media.sort((a, b) => Object.keys(SLOTS).indexOf(a.slot) - Object.keys(SLOTS).indexOf(b.slot));

    const report = {
      park: cleanText(body.park),
      name: cleanText(body.name),
      note: cleanText(body.note),
      at: now(),
    };

    let notionUrl = null;
    let notionError = null;
    try {
      notionUrl = await createNotionPage(report, media);
    } catch (err) {
      // 写真は GCS に保存済みなので、Notion だけ失敗しても受付は成功扱いにする
      console.error('Notion への記録に失敗しました', err);
      notionError = 'Notion への記録に失敗しました。管理者に連絡してください。';
    }

    return { uploadId, media: media.map(({ slot, url }) => ({ slot, url })), notionUrl, notionError };
  }

  async function createNotionPage(report, media) {
    if (!notionToken || !notionDatabaseId) throw new Error('Notion の設定がありません');

    const text = value => ({ rich_text: value ? [{ text: { content: value } }] : [] });
    const filesOf = slot =>
      media
        .filter(m => m.slot === slot)
        .map(m => ({ name: m.objectName.split('/').pop(), type: 'external', external: { url: m.url } }));

    const stamp = new Date(report.at.getTime() + 9 * 3600 * 1000).toISOString().slice(0, 16).replace('T', ' ');
    const title = `${stamp} ${report.park || '駐車場未選択'}`;

    const children = [];
    if (report.note) {
      children.push({ object: 'block', type: 'paragraph', paragraph: { rich_text: [{ text: { content: report.note } }] } });
    }
    for (const m of media) {
      const type = SLOTS[m.slot].kind === 'image' ? 'image' : 'video';
      children.push({ object: 'block', type, [type]: { type: 'external', external: { url: m.url } } });
    }

    const res = await fetchImpl('https://api.notion.com/v1/pages', {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${notionToken}`,
        'Notion-Version': '2022-06-28',
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({
        parent: { database_id: notionDatabaseId },
        properties: {
          件名: { title: [{ text: { content: title } }] },
          日時: { date: { start: report.at.toISOString() } },
          駐車場: text(report.park),
          送信者: text(report.name),
          メモ: text(report.note),
          写真1: { files: filesOf('photo1') },
          写真2: { files: filesOf('photo2') },
          動画: { files: filesOf('video') },
        },
        children,
      }),
    });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(`Notion API ${res.status}: ${data.message || ''}`);
    return data.url || null;
  }

  // ---------- HTTP の入口 ----------
  return async function handler(req, res) {
    const origin = req.get ? req.get('origin') : req.headers?.origin;
    if (origin && allowedOrigins.includes(origin)) {
      res.set('Access-Control-Allow-Origin', origin);
      res.set('Vary', 'Origin');
    }
    res.set('Access-Control-Allow-Methods', 'POST, OPTIONS');
    res.set('Access-Control-Allow-Headers', 'Content-Type');
    res.set('Access-Control-Max-Age', '3600');
    if (req.method === 'OPTIONS') return res.status(204).send('');
    if (req.method !== 'POST') return res.status(405).json({ error: 'POST のみ受け付けます' });

    let body = req.body;
    if (typeof body === 'string') {
      try { body = JSON.parse(body); } catch { body = {}; }
    }
    body = body || {};

    try {
      const path = (req.path || '/').replace(/\/+$/, '');
      if (path.endsWith('/sign')) return res.json(await sign(body));
      if (path.endsWith('/complete')) return res.json(await complete(body));
      return res.status(404).json({ error: '見つかりません' });
    } catch (err) {
      if (err instanceof HttpError) return res.status(err.status).json({ error: err.message });
      console.error(err);
      return res.status(500).json({ error: '受付でエラーが起きました。少し待ってから再度お試しください' });
    }
  };
}

module.exports = { createApp, SLOTS };
