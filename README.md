# 確定申告データ Excel → 所得税の達人 転記ツール

約300人分の申告データ(Excel)を所得税の達人へ移すためのツール。

| 段階 | コマンド | 出力(すべて `out/`) |
|---|---|---|
| 1. 人ごとの判定 | `python -m jrd classify` | `plan.csv`(決算書種類 × 繰越有無 → 上書き/新規作成)、`plan_errors.csv`、`only_in_tatsujin.csv` |
| 2. 取り込みCSV | `python -m jrd convert` | `import_wide.csv`(1人1行)、`import_long.csv`(1人×1項目で1行)、`convert_errors.csv`、`review_blanks.csv` |
| 3. 決算書の画面入力 | `python -m jrd input` | `progress.jsonl`(1人ごとのログ。再実行で続きから) |
| 進み具合 | `python -m jrd status` | |

**個人情報の扱い**: `data/` と `out/` と Excel・CSV は `.gitignore` で除外してあり、git には入らない。
検証は `python tools/make_dummy.py` で作る架空データで行う。

## 準備

```bash
pip install -r requirements.txt
```

設定は `config/` の3ファイル。`【要確認】` の箇所を実物に合わせて書き換える。

- `settings.yaml` … Excelの場所・シート名・列名、文字コード、日付形式、**空欄ルール**
- `import_fields.yaml` … 取り込みCSVの列(順番 = 達人の取り込み仕様の順番)
- `kessan_fields.yaml` … 決算書画面の項目順・Tab回数・画面の開き方・合計欄

## 安全のための動き

- **値が1つでもおかしい人は、その人を丸ごと出さない/入力しない**(半端な状態を作らない)。理由は `*_errors.csv` に出る。
- **繰越ありで空欄**のセルは、既定(`blank_policy.carryover: error`)では処理せず `review_blanks.csv` に出す。
  ルールが決まったら `keep`(前期を残す)/`clear`(消す)に変えるか、項目ごとに `on_blank:` を書く。
  Excelのセルに `前期` / `-` と書けば、その1セルだけ明示的に「残す/消す」にできる。
- 画面入力の前に、Excel内で決算書の計算(収入−経費=所得)が合うか検算し、合わない人は画面に触らない。
- 入力後に画面の合計を読み、Excelと違えば**保存せずに停止**する(合計欄の読み取り設定 `total.control` が必要。未設定なら「合計未確認」として記録)。
- キーを送る前に毎回、前面のウィンドウが達人かを確認し、違えば停止する。
- 止めたいとき: **マウスを画面の左上隅に動かす**、または `out/STOP` というファイルを置く。
- 入力途中で止まった人は、再実行しても自動ではやり直さない。画面を確認してから `--retry 顧客コード` を付ける
  (新規の人は枠だけ作られている可能性があるため)。

## 試運転の手順(4パターン × 1人)

```bash
python -m jrd classify
python -m jrd input --dry-run --kind blue --carry あり --limit 1
```
で押すキーを確認 → Windows の達人PCで `--dry-run` を外し、`--skip-save` 付きで画面を目で確認 → 問題なければ保存ありで。
`blue/shushi × あり/なし` の4通りで繰り返してから、`--limit` を外して全員へ。

## 未決事項(これが決まるまで本番は不可)

1. 繰越ありの人で、Excelに値がない項目は前期を残すか消すか → `settings.yaml` の `blank_policy`
2. 達人の取り込み仕様(列の順番・文字コード・日付形式)→ `import_fields.yaml` / `settings.yaml`
   ※ 取り込みCSVで**空欄の列が既存値を消すのか残すのか**も達人の仕様次第なので要確認
3. 決算書画面でTab移動が使えるか、項目の並び → `kessan_fields.yaml`
4. 決算書画面のスクリーンショット(個人情報を隠したもの)と、Excel側の決算書項目の列名
5. 寄附金・生命保険がExcelでどう並んでいるか(今は `寄附金1_寄附先, 寄附金1_金額, …` の横並びを想定)

## テスト

```bash
python -m pytest -q
```
