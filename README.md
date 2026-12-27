# get-kindle-samples

Amazon「コンテンツと端末の管理（MYCD）」から Kindle サンプル一覧を取得し、**ダウンロード済み／未ダウンロードの区別**、**50%ポイント還元対象**、**セール対象（割引率・参考価格）**、**Kindle+（旧 Kindle Unlimited）対象**をひと目で確認できる CSV / 単一 HTML を生成するツールです。

Python **標準ライブラリのみ**で動作し、外部パッケージのインストールは不要です。

## ファイル構成

| ファイル | 役割 |
|---|---|
| `extract_kindle_samples.js` | Amazon MYCD ページの DevTools Console で実行し、登録端末と全サンプルを `kindle_samples_raw.json` として書き出すスクリプト |
| `extract_kindle_books.js` | Amazon MYCD ページの DevTools Console で実行し、購入済み＋Kindle+／Prime Reading 貸出中などの全所有本（サンプル除外）を `kindle_books_raw.json` として書き出すスクリプト |
| `fetch_kindle_points.js` | Amazon.co.jp の DevTools Console で実行し、対象 ASIN の価格・通常価格・割引率・セール種別・獲得ポイント・還元率・Kindle+（旧 Kindle Unlimited）対象を取得して `kindle_points.json` を書き出すスクリプト（4並列・安全停止・途中保存対応） |
| `lister.py` | 取得済み JSON から BOM 付き UTF-8 の CSV と、検索・フィルタ・並び替え可能な単一 HTML を生成する CLI ツール |
| `test_lister.py` | `unittest` ベースのテストスイート |

## 使い方

### 1. サンプル一覧を抽出する

1. 以下のコマンドで抽出用 JavaScript をクリップボードにコピーします（Windows）。
   ```powershell
   python lister.py --copy-js
   ```
2. PC ブラウザで Amazon にログインし、[コンテンツと端末の管理](https://www.amazon.co.jp/hz/mycd/digital-console/contentlist/booksAll/dateDsc/) を開きます。
3. `F12` キー → **Console** タブに貼り付けて Enter を押します（初回に警告が出たら `allow pasting` と入力）。
4. `kindle_samples_raw.json` が自動ダウンロードされます。

### 2. CSV / HTML を生成する

```powershell
python lister.py --open
```

- `Downloads` フォルダの最新 `kindle_samples_raw*.json` を自動検出します。
- `output/kindle_samples.csv`（Excel 対応 UTF-8 BOM 付き）と `output/kindle_samples.html`（単一ファイル）を生成し、ブラウザで開きます。

### 3. 50%ポイント還元・セール対象を確認する

1. 生成された `output/kindle_samples.html` の右上で件数（`未確認 50件` / `100件` / `300件` / `全未確認` / `表示中のみ再確認`）を選び、**取得 JS をコピー**ボタンをクリックします（CLI の `python lister.py --copy-points-js 100` でも可）。
2. `https://www.amazon.co.jp/` にログインした状態で `F12` → **Console** タブに貼り付けて Enter を押します。
   - 4 並列で動作し、100 件あたり約 30 秒目安です。
   - 途中で止めて取得済み分を保存したい場合は Console で `stopKindlePoints()` を実行します。
   - 429 / 503 や CAPTCHA・確認画面を検出した場合は、リトライや突破を行わずに即座に安全停止し、取得済み分を途中保存します。
3. `kindle_points.json` がダウンロードされたら、以下を再実行すると既存キャッシュ（`output/kindle_points_cache.json`）に自動マージされて HTML / CSV に反映されます。
   ```powershell
   python lister.py --open
   ```

### 4. 所有本（購入済み＋Kindle+／Prime Reading 貸出中）を一覧化する

サンプルとは別ファイル（`output/kindle_books.csv` / `output/kindle_books.html`）として出力します。

1. 所有本抽出用 JavaScript をクリップボードにコピーします（Windows）。
   ```powershell
   python lister.py --copy-books-js
   ```
2. PC ブラウザで Amazon にログインし、[コンテンツと端末の管理](https://www.amazon.co.jp/hz/mycd/digital-console/contentlist/booksAll/dateDsc/) を開きます。
3. `F12` キー → **Console** タブに貼り付けて Enter を押すと、`kindle_books_raw.json` が自動ダウンロードされます。
4. CSV / HTML を生成して開きます。
   ```powershell
   python lister.py --books --open
   ```

- デモ確認: `python lister.py --books --demo --open`
- 購入済みのみ出力: `python lister.py --books --only-purchased`

### 5. その他のモード

- **デモデータで試す**:
  ```powershell
  python lister.py --demo --open
  ```
- **Windows 版 Kindle for PC のローカルキャッシュから一覧化する**:
  ```powershell
  python lister.py --from-pc --open
  ```

## 主な CLI オプション

| オプション | 説明 |
|---|---|
| `input` | 入力 JSON パス（省略時は自動検出） |
| `--books` | 所有本モード（購入済み＋Kindle+／Prime Reading 貸出中をサンプルと別ファイルで一覧化） |
| `--copy-js` | `extract_kindle_samples.js` をクリップボードにコピー |
| `--copy-books-js` | `extract_kindle_books.js` をクリップボードにコピー |
| `--only-purchased` | 所有本モードで購入済みのみ出力 |
| `--copy-points-js [N]` | 未確認サンプル先頭 N 件（デフォルト `100`、`0` で全未確認）のポイント・セール取得 JS をコピー |
| `--concurrency N` | ポイント・セール取得 JS の同時並列数（デフォルト `4`） |
| `--points PATH...` | ポイント JSON ファイルを手動指定（省略時は自動検出してキャッシュにマージ） |
| `--point-threshold N` | 50%還元対象とみなす還元率しきい値 %（デフォルト `45`） |
| `--sale-threshold N` | セール対象とみなす割引率しきい値 %（デフォルト `20`） |
| `--only-50-point` | 50%ポイント還元対象のみ出力 |
| `--only-sale` | セール対象のみ出力 |
| `--only-deals` | 50%還元対象またはセール対象のみ出力 |
| `--only-kindle-plus` | Kindle+（旧 Kindle Unlimited）対象のみ出力（エイリアス `--only-ku`） |
| `--only-downloaded` | ダウンロード済みサンプルのみ出力 |
| `--inspect` | 入力 JSON の構造を診断表示 |
| `--out-dir DIR` | 出力先ディレクトリ（デフォルト `output/`） |
| `--open` | 生成した HTML を既定のブラウザで開く |

## テスト

```powershell
python -m unittest discover -v
```

## 注意事項

- 個人利用を目的としています。Amazon の UI や内部 API 仕様の変更により動作しなくなる場合があります。
- 生成された `output/` や抽出 JSON（`kindle_samples_raw*.json` / `kindle_books_raw*.json` / `kindle_points*.json`）にはご自身のライブラリ情報や端末名が含まれるため、`.gitignore` で除外しています。
- 過度なリクエストは避け、429 / CAPTCHA が表示された場合は時間をおいてから実行してください。
