import pandas as pd
from datetime import datetime

def main():
    print("Obic7 本支店勘定 48列CSV作成処理を開始します...")

    # 1. 元データのダミー作成（実務では別システムやExcelから読み込む想定）
    # 例：本社（部門000）が、福岡支店（002）と佐賀支店（005）の経費を立替払いしたシナリオ
    data = {
        '発生日': ['20261130', '20261130'],
        '支店コード': ['002', '005'],
        '勘定科目': ['通信費', '消耗品費'],
        '金額': [15000, 8500],
        '摘要': ['ダミーテレコム 11月分', '株式会社テストサプライ 11月分']
    }
    df_input = pd.DataFrame(data)

    # 2. Obic7取込用の48列リストを作成
    output_rows = []
    
    for index, row in df_input.iterrows():
        # 初期値として空文字を48個持つリスト（1行分）を作成
        obic_row = [""] * 48
        
        # リバースエンジニアリングした仕様に基づき、特定の列に値をマッピング
        # ※Pythonのリストは0番目から始まるため、[0]が1列目になります。
        
        # 日付情報
        obic_row[0] = row['発生日']          # 1列目: 伝票日付
        
        # 借方情報（経費発生部門＝各支店）
        obic_row[2] = row['支店コード']      # 3列目: 借方部門コード
        obic_row[3] = row['勘定科目']        # 4列目: 借方勘定科目
        obic_row[6] = row['金額']            # 7列目: 借方金額
        
        # 貸方情報（本社立替＝本支店勘定など、本社部門を想定）
        obic_row[9] = '000'                  # 10列目: 貸方部門コード（本社）
        obic_row[10] = '本支店勘定'          # 11列目: 貸方勘定科目
        obic_row[13] = row['金額']           # 14列目: 貸方金額
        
        # 摘要・備考など
        obic_row[19] = row['摘要']           # 20列目: 摘要
        
        # 完成した1行をリストに追加
        output_rows.append(obic_row)

    # 3. pandasのデータフレームに変換
    df_obic7 = pd.DataFrame(output_rows)

    # 4. CSV出力（日本のERP向けにShift-JIS(cp932)を指定し、ヘッダー行は出力しない）
    today_str = datetime.today().strftime('%Y%m%d')
    output_filename = f'obic7_import_{today_str}.csv'
    
    df_obic7.to_csv(output_filename, index=False, header=False, encoding='cp932')

    # 5. ターミナルでの結果確認
    print(f"✅ Obic7用CSVの作成が完了しました！")
    print(f"出力ファイル: {output_filename}")
    print(f"データ構造: {len(df_obic7)}行 × {len(df_obic7.columns)}列")

if __name__ == "__main__":
    main()