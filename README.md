# スケジュールボード（ガントチャート）

Excel をデータの置き場にした、単一 HTML のガントチャートアプリです。
顧客システム開発の PM 向けに、Excel 管理で崩れがちなマスタースケジュールを
「1 つの HTML を開くだけ」で見る・直す・ステコミ資料に出す、を目的にしています。

## 使い方

1. `gantt-v1.0.html` を Edge か Chrome で開きます（サーバー不要、ダブルクリックで OK）。
2. 「Excelを開く」でデータ用 Excel を選びます。
3. ガント上でドラッグして移動・期間変更、編集後は保存で Excel に書き戻します。

詳しい操作はアプリ内のヘルプ（`tools/help.html` が元）を見てください。

### 主な仕様
- 日数は稼働日で数えます。非稼働日は曜日指定＋休日・出勤日で設定できます。
- 開始日＝終了日の項目はマイルストン（◆）で表示します。
- 階層は 見出し → 項 → 通常スケジュール。
- 用語: **スケジュール**＝ガントの 1 行、**項目**＝スケジュール内の帯（開始日・終了日を持つ）。

## サンプルデータ

`samples/サンプル_基幹刷新プロジェクト.xlsx` は架空の会社「サンプル商事」の基幹システム刷新プロジェクトです
（見出し 5・項 14・スケジュール 98 件・項目 279 個。マイルストン、先行項目の連動、日付未定の項目、遅延ステータスを含みます）。
`gantt-v1.0.html` を開いて「Excelを開く」でこのファイルを選ぶと、すぐに動きを試せます。

## ファイル構成

| パス | 内容 |
|---|---|
| `gantt-v1.0.html` | 正式リリース版 v1.0（r36）。普段使うのはこれ |
| `gantt-beta.html` | β版（r34 で凍結） |
| `gantt-alpha.html` | α版（r22 で凍結） |
| `tools/release_build.py` | v1.0 のビルドスクリプト |
| `tools/beta_build.py` / `tools/alpha_build.py` | β版・α版のビルドスクリプト |
| `tools/extraNN.txt` | ビルド時に順に `exec` される差分パッチ |
| `tools/help.html` | アプリ内ヘルプの元 |
| `tools/rev.txt` | ビルド番号（ビルドのたびに +1） |
| `design/gantt-mock.html` | 画面モック（ビルドの元ソース。サンプルの名前は架空のものに置き換え済み） |
| `samples/` | 架空プロジェクトのサンプルExcel |

## ビルド方法

`release_build.py` は `design/gantt-mock.html` を元に、置換と `tools/extraNN.txt` の
パッチを当てて、ライブラリを埋め込んだ単一 HTML を出力します。

必要なもの（スクリプト冒頭の `SP` フォルダーに置く）:
- `merged.json`（`hol` キーに祝日一覧）
- `jsstyle/package/` … npm の `xlsx-js-style`（`npm pack xlsx-js-style` を展開）
- `h2i/package/` … npm の `html-to-image`（`npm pack html-to-image` を展開）
- `help.html`, `extra28.txt`〜`extra37.txt`（`tools/` からコピー）

スクリプト内のパス（`SP`、`/mnt/project-files/...`）は作成時の環境のものです。
手元でビルドするときは、このリポジトリの場所に合わせて書き換えてください。

```
python3 tools/release_build.py   # → gantt-v1.0.html を出力、rev.txt を +1
```

## データについて

顧客データ（実際のスケジュール Excel や出力ファイル）はこのリポジトリに含めていません。
`.gitignore` で `samples/` 以外の `.xlsx` は入らないようにしています。
