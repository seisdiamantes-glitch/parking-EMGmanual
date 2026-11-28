# 写真・動画の受付プログラム（設定手順）

緊急ポータルの「📷 緊急時の写真・動画の共有サイト」（`emergency_media.html`）から送られた写真2枚・動画1本を
Google Cloud Storage（GCS）に保管し、Notion のデータベースに1件ずつ記録するためのプログラムです。

```
スマホ ──①送信許可を依頼──▶ 受付プログラム（Cloud Run functions）──③記録──▶ Notion
   └──②写真・動画を直接送る──▶ GCS ──────────────④表示──────────────────┘
```

- 大きな動画は受付プログラムを通らず、GCS に直接届きます（15分だけ有効な「署名付きURL」を使用）
- 送れるのは「合言葉」を知っている人だけです
- 鍵ファイル（サービスアカウントキー）は作りません

作業はすべてブラウザで行えます。所要時間は合計 1〜2 時間が目安です。
`【】` で囲んだところは、自分の値に置き換えてください。

---

## 1. Google Cloud の準備（約20分）

1. <https://console.cloud.google.com> に Google アカウントでログインする
2. 画面上部のプロジェクト選択 →「新しいプロジェクト」→ 名前を付けて作成（例: `parking-emg-media`）
3. 左上メニュー →「お支払い」で請求先アカウント（クレジットカード）を紐づける
4. 「お支払い」→「予算とアラート」で、月 500 円などの予算アラートを作る（使いすぎ防止）
5. 画面右上の `>_`（Cloud Shell をアクティブにする）を押す。以降のコマンドはここに貼り付けて Enter で実行します

Cloud Shell で、まず共通の値を設定します（Cloud Shell を開き直したら、このブロックだけもう一度実行）。

```bash
PROJECT_ID=【プロジェクトID（例: parking-emg-media）】
REGION=asia-northeast1
BUCKET=【バケット名。世界で重複不可（例: parking-emg-media-2026）】
SA=media-upload@${PROJECT_ID}.iam.gserviceaccount.com
gcloud config set project $PROJECT_ID
```

必要な機能を有効にします（数分かかります）。

```bash
gcloud services enable cloudfunctions.googleapis.com run.googleapis.com cloudbuild.googleapis.com \
  artifactregistry.googleapis.com storage.googleapis.com secretmanager.googleapis.com \
  iamcredentials.googleapis.com
```

## 2. 保管場所（GCS バケット）を作る（約10分）

```bash
# バケットを東京リージョンに作成
gcloud storage buckets create gs://$BUCKET --location=$REGION --uniform-bucket-level-access

# スマホから直接アップロードできるようにする（CORS 設定）
git clone https://github.com/seisdiamantes-glitch/parking-EMGmanual.git
gcloud storage buckets update gs://$BUCKET --cors-file=parking-EMGmanual/functions/media_upload/cors.json

# 365日たったファイルを自動削除する（保管期間を変えるなら数字を変更）
echo '{"rule":[{"action":{"type":"Delete"},"condition":{"age":365}}]}' > lifecycle.json
gcloud storage buckets update gs://$BUCKET --lifecycle-file=lifecycle.json
```

### Notion で写真を表示できるようにする

Notion が写真・動画を表示するには、ファイルをインターネットから読める状態にする必要があります。
ファイル名は推測できないランダムな文字列になり、一覧表示（どんなファイルがあるかの閲覧）はできない設定にします。
「リンクを知っている人だけが見られる」状態です。

```bash
gcloud storage buckets update gs://$BUCKET --no-public-access-prevention
gcloud storage buckets add-iam-policy-binding gs://$BUCKET \
  --member=allUsers --role=roles/storage.legacyObjectReader
```

> `roles/storage.legacyObjectReader` は「ファイル名を知っていれば読める」だけの権限です。
> `objectViewer` はファイル一覧まで見えてしまうので使わないでください。

## 3. Notion の準備（約15分）

1. <https://www.notion.so/my-integrations> →「新しいインテグレーション」を作る（名前の例: `緊急写真受付`、種類は「内部」）
2. 表示される「内部インテグレーションシークレット」（`ntn_` で始まる文字列）を控える。**チャットやメールには貼らず**、手順4でそのまま Cloud Shell に入力します
3. 写真を一覧したい Notion ページに「データベース - インライン」を作り、次の列（プロパティ）を用意する。**列名は一字一句この通りに**してください

   | 列名 | 種類 |
   | --- | --- |
   | 件名 | タイトル（最初からある「名前」列を名前変更） |
   | 日時 | 日付 |
   | 駐車場 | テキスト |
   | 送信者 | テキスト |
   | メモ | テキスト |
   | 写真1 | ファイル&メディア |
   | 写真2 | ファイル&メディア |
   | 動画 | ファイル&メディア |

4. そのページ右上の「…」→「接続」→ 手順1で作ったインテグレーションを選び、アクセスを許可する
5. データベースの「…」→「ビューのリンクをコピー」。URL の `notion.so/` の後ろ、`?v=` の前にある 32 文字がデータベースIDです
   - 例: `https://www.notion.so/xxxx/0123456789abcdef0123456789abcdef?v=...` → `0123456789abcdef0123456789abcdef`

> ギャラリービューにして「カードのプレビュー」を「写真1」にすると、写真が並んで見やすくなります。

## 4. 受付プログラムを公開する（約30分）

### 4-1. 秘密情報を Secret Manager に登録

```bash
# Notion のシークレット（入力しても画面に表示されません。貼り付けて Enter → Ctrl+D）
gcloud secrets create notion-token --data-file=-

# ポータル用の合言葉（同じく入力して Enter → Ctrl+D）
gcloud secrets create upload-passcode --data-file=-
```

> 合言葉を変えたいときは `gcloud secrets versions add upload-passcode --data-file=-` で新しい値を登録し、
> 4-3 のデプロイをもう一度実行します。

### 4-2. 受付プログラム専用のアカウントと権限

```bash
gcloud iam service-accounts create media-upload --display-name="緊急写真受付"

# バケットへの書き込み・確認
gcloud storage buckets add-iam-policy-binding gs://$BUCKET --member=serviceAccount:$SA --role=roles/storage.objectAdmin

# 署名付きURLを作るための権限（鍵ファイルを使わずに署名する）
gcloud iam service-accounts add-iam-policy-binding $SA --member=serviceAccount:$SA --role=roles/iam.serviceAccountTokenCreator

# 秘密情報の読み取り
for s in notion-token upload-passcode; do
  gcloud secrets add-iam-policy-binding $s --member=serviceAccount:$SA --role=roles/secretmanager.secretAccessor
done
```

### 4-3. デプロイ

```bash
NOTION_DATABASE_ID=【手順3-5のデータベースID】
cd ~/parking-EMGmanual && git pull && cd functions/media_upload

gcloud functions deploy media-upload \
  --gen2 --runtime=nodejs20 --region=$REGION \
  --source=. --entry-point=mediaUpload --trigger-http --allow-unauthenticated \
  --service-account=$SA --memory=256Mi --timeout=60s --max-instances=3 \
  --set-env-vars=BUCKET=$BUCKET,NOTION_DATABASE_ID=$NOTION_DATABASE_ID,ALLOWED_ORIGINS=https://seisdiamantes-glitch.github.io \
  --set-secrets=NOTION_TOKEN=notion-token:latest,UPLOAD_PASSCODE=upload-passcode:latest
```

> デプロイが「Build failed … permission」で止まる場合は、次を実行してからもう一度デプロイしてください。
>
> ```bash
> PROJECT_NUMBER=$(gcloud projects describe $PROJECT_ID --format='value(projectNumber)')
> gcloud projects add-iam-policy-binding $PROJECT_ID \
>   --member=serviceAccount:${PROJECT_NUMBER}-compute@developer.gserviceaccount.com --role=roles/cloudbuild.builds.builder
> ```

「Allow unauthenticated invocations?」と聞かれたら `y`。最後に表示される `url:`（`https://media-upload-…run.app`）を控えます。

> `--allow-unauthenticated` はポータルから呼べるようにするための設定です。合言葉がないと何もできません。

## 5. ポータルに設定する

`emergency_media.html` の上の方にある2行を書き換えて、GitHub に反映します。

```js
const MEDIA_API_URL = 'https://media-upload-xxxxx-an.a.run.app';   // 手順4-3の url
const NOTION_GALLERY_URL = 'https://www.notion.so/…';               // 写真を一覧する Notion ページの共有リンク
```

`NOTION_GALLERY_URL` は、送信後の「Notion で見る」「共有する」ボタンで使われます。
共有先の人が Notion のアカウントを持っていない場合は、そのページを「Web で公開」にするか、
共有先をワークスペースに招待してください。

## 6. 動作確認

1. スマホでポータル →「📷 緊急時の写真・動画の共有サイト」を開く
2. 駐車場を選び、写真を1枚選んで、合言葉を入れて「送信する」
3. 「送信しました」と出たら「Notion で見る」で写真が表示されることを確認
4. 「共有する」で LINE などの共有メニューが開くことを確認

うまくいかないとき:

| 表示されるメッセージ | 確認すること |
| --- | --- |
| 送信先が未設定です | 手順5の `MEDIA_API_URL` |
| 合言葉が違います | 4-1 で登録した合言葉（前後の空白や改行に注意） |
| アップロードに失敗しました（403） | 4-2 の権限、手順2の CORS 設定 |
| Notion への記録に失敗しました | 手順3の列名・種類、手順3-4の「接続」、データベースID |

詳しいエラーは Cloud コンソールの「Cloud Run」→「media-upload」→「ログ」で見られます。

## 設定値の一覧

| 環境変数 | 内容 | 既定値 |
| --- | --- | --- |
| `BUCKET` | 保管先のバケット名 | （必須） |
| `NOTION_DATABASE_ID` | 記録先の Notion データベースID | （必須） |
| `NOTION_TOKEN` | Notion のシークレット（Secret Manager） | （必須） |
| `UPLOAD_PASSCODE` | ポータルの合言葉（Secret Manager） | （必須） |
| `ALLOWED_ORIGINS` | 呼び出しを許可するサイト（カンマ区切り） | `https://seisdiamantes-glitch.github.io` |
| `MAX_IMAGE_MB` | 写真1枚の上限 | `20` |
| `MAX_VIDEO_MB` | 動画1本の上限 | `300` |

上限を変えたら `emergency_media.html` の `MAX_IMAGE_MB` / `MAX_VIDEO_MB` も合わせてください。

## 開発者向け

```bash
npm install
npm test     # Google Cloud や Notion には接続しないテスト
```
