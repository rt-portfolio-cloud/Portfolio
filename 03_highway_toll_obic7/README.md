# 高速道路通行料 車両別集計・OBIC7仕訳CSV自動生成ツール

## 概要
複数拠点（本社・A営業所・B営業所）で利用するETCカードの高速道路通行料明細（PDFから構造化したJSON）をもとに、**車両別集計Excel**および**基幹会計システム「OBIC7」取込用の48列短形式仕訳CSV**を自動生成するツールです。

※本リポジトリでは機密保護のため、取引先コード・銀行コード・ETCカード番号・車両番号・摘要などをすべてダミーデータへ置換しています。また、社内用のExcelテンプレート（`assets/highway_toll_template.xlsx`）は非公開のため、テンプレート未配置時はExcel生成をスキップし、OBIC7取込用CSVの生成・検証デモとして動作する仕様にしています。

## 主な処理・実装のポイント

1. **厳格な入力バリデーションと検算チェック**
   - 必須項目・日付整合性（支払日が走行月末以降であること）・カード番号の重複チェックを実施。
   - マスタ（`sample_vehicle_master.csv`）との突き合わせにより、未登録カードや欠損カードを検知して自動分類エラーを防止。
   - 車両ごとの利用額・割引額の合算値と、請求書全体の特別割引・最終請求額が1円単位で一致しない場合はエラーで停止するフェイルセーフ設計。

2. **OBIC7仕様に準拠した仕訳CSV生成（本支店勘定・諸口対応）**
   - 計上仕訳（4行：消費税の税込金額から内税を逆算し、拠点・補助科目・税区分を自動設定）と、支払仕訳（6行：各営業所の未払金を本支店勘定へ振り替え、本社伝票で諸口勘定 `9999` を中継して当座預金から一括支払）の計10行を生成。
   - **48列固定フォーマット・文字コード `CP932`・改行コード `CRLF`** で出力。
   - 出力前に全行の貸借一致および諸口勘定のゼロ相殺を検証し、さらにファイル保存後に再読み込みして文字コード・改行コード・内容の一致を自動確認。

3. **車両別集計Excelの自動生成（テンプレート連携時）**
   - `openpyxl` を用いて、マスタ定義に沿った行配置・令和表記のタイトル更新・特別割引の反映およびSUM数式を自動書き込み。
   - 保存後にブックを再オープンし、合計セルや特別割引セルの数式・値が正しく保持されているかを自動検証。

4. **ダミーデータによる再現テスト環境**
   - `scripts/generate_mock_data.py` を実行することで、12枚のダミーETCカード明細（`mock_input.json`）と車両マスタ（`references/sample_vehicle_master.csv`）を即座に生成し、ローカル環境で動作確認が可能。

## ファイル構成
- `scripts/generate_excel.py`：バリデーション・Excel生成・OBIC7取込用CSV生成スクリプト本体
- `scripts/generate_mock_data.py`：動作確認用のダミーJSONおよびマスタCSV生成スクリプト
- `references/sample_vehicle_master.csv`：ETCカードと所属拠点・出力行の対応マスタ（ダミー）
- `references/obic7-csv-spec.md`：OBIC7取込用48列CSVの仕様および完成条件まとめ
- `mock_input.json`：入力用ダミーデータ（PDF抽出JSONのモック）

## 実行方法

### 必要環境・ライブラリ
- Python 3.10以上
- `openpyxl`

```bash
pip install openpyxl
```

### 実行コマンド
`03_highway_toll_obic7` フォルダ内で以下を実行します。

```bash
# 1. （必要に応じて）ダミーの入力JSONと車両マスタを生成
python scripts/generate_mock_data.py

# 2. OBIC7取込用仕訳CSVを生成（テンプレート未配置時はCSVのみ生成されます）
python scripts/generate_excel.py --input mock_input.json --output-dir .
```

実行に成功すると、同フォルダ内に `ETC01YYYYMMDDHHMM.csv` が出力され、ターミナルに集計結果と検算サマリーがJSON形式で表示されます。

## 使用技術
- Python（標準ライブラリ：`csv`, `json`, `argparse`, `pathlib`, `zoneinfo`）
- `openpyxl`