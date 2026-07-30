# 生産計画リスクチェックツール

新しい生産計画(Excel)がアップされたときに、設定した条件と照らし合わせて
生産リスク(リードタイム不足・テストCapa超過)がないかを確認し、警告を出す
ツールです。

依存ライブラリなし(Python標準ライブラリのみ)。openpyxl / pandas のインストールは不要です。

## 使い方

```bash
python3 check_plan_risks.py <対象のExcelファイル> [--as-of YYYY-MM] [--config config.json] [--output report.md]
```

- `--as-of` : 判定基準月。省略時は実行日の月。
- `--config` : 判定条件ファイル(既定 `config.json`)。
- `--output` : Markdownレポートの出力先(既定 `<入力ファイル名>_risk_report.md`)。

コンソールに結果を表示し、同じ内容を Markdown ファイルにも保存します。
リスクが1件でもあれば終了コード1、なければ0を返すので、CIや他ツールから
呼び出す運用にも組み込めます。

サンプル:

```bash
python3 check_plan_risks.py samples/sample_production_plan.xlsx --as-of 2026-07
```

## 判定しているリスク

`config.json` で以下を設定しています(今後条件を追加・変更する場合はこのファイルを編集してください)。

1. **リードタイム(LT)不足**
   - CTR全体の標準LT: 5か月(`default_lead_time_months`)
   - 基板LT 6か月が適用されるCTR(`lead_time_overrides`): T8229-CAR, KAIROS_2S-CAR,
     KAIROS_4-CAR, KAIROS_5-CAR, KAIROS_5-R4, KAIROS_5-R5
   - シート内の「対前回差異」列(前回案からの変更量)が0でない月について、
     基準月からその対象月までの月数が必要LTに満たない場合に警告します。
     (前回案から変わっていなければ、前回のLT期間内に既に手配できているはずなので対象外)
   - 既定では増加・減少どちらの変更も警告対象です(`flag_decrease_as_risk`)。

2. **テストCapa超過**
   - KAIROS_4-CAR と KAIROS_5-CAR の当該月の計画数量を合算し、
     2026年12月まで800,000、2027年1月以降1,200,000の上限と比較します(`capacity_rules`)。

## このツールが前提にしていること(仮定)

以下はExcelの実物1枚から読み取った仕様です。テンプレートが変わった場合や、
判定の考え方が意図と違う場合はここを確認してください。

- **入力シートの構造**: `CTR_1` という文字列が入っているセルをヘッダー行・
  製品名列の目印として自動検出します。その1行上を「前回案/今回生販案/
  対前回差異」などのブロック見出し行として扱います(結合セルではなく、
  各ブロックの先頭列のみに見出し文字列が入っている前提)。
- **年度⇒西暦の変換**: ブロック見出し中の `FY26` 等の表記と、見出し行の
  月名(`4月`など)から西暦年月を算出します(日本の年度=4月始まり)。
- **テストCapaの単位**: ユーザー指定の「800kp/月」「1,200kp/月」は、
  シート上の数値がそのまま800,000 / 1,200,000であるとみなして設定しています
  (シート上の値の桁数から逆算した仮定です)。単位の解釈が違う場合は
  `config.json` の `capacity_rules[].schedule[].limit` を修正してください。
- **テストCapaの合算範囲**: KAIROS_4-CAR と KAIROS_5-CAR は同じテスターを
  共有している前提で合算して上限と比較しています。実際には各製品を個別に
  判定したい場合は、`capacity_rules` を製品ごとに分割してください
  (`config.json` にコメントあり)。

## ファイル構成

- `check_plan_risks.py` : メインのCLIツール
- `xlsx_reader.py` : 依存ライブラリなしの最小限のxlsx読み取りモジュール
- `config.json` : 判定条件(LT・Capaルール)
- `samples/sample_production_plan.xlsx` : 動作確認用サンプル(アップロードされたファイル)
- `tests/test_check_plan_risks.py` : 自動テスト

## テスト

```bash
python3 -m unittest discover -s tests
```
