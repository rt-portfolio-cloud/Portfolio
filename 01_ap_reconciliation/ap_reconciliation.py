import pandas as pd
from datetime import datetime

def main():
    print("処理を開始します...")

    # 1. データの読み込み
    # ※実務ではバクラクやObic7から出力したCSVを想定。ここではポートフォリオ用のダミーデータを使用。
    input_file = 'ap_data.csv'
    
    try:
        df = pd.read_csv(input_file, encoding='utf-8')
    except FileNotFoundError:
        print(f"エラー: {input_file} が見つかりません。同じフォルダに配置してください。")
        return

    # 2. 「未払」ステータスのデータのみを抽出（消込対象の特定）
    unpaid_df = df[df['ステータス'] == '未払']

    # 3. 支払先ごとに未払金額を集計（振込データやFBデータの土台を作成）
    # 経理実務での支払漏れや二重支払いを防ぐためのグルーピング処理
    summary_df = unpaid_df.groupby('支払先')['請求金額'].sum().reset_index()
    summary_df.columns = ['支払先', '合計支払予定額']

    # 4. 今日の日付を入れて出力ファイル名を作成
    today_str = datetime.today().strftime('%Y%m%d')
    output_filename = f'payment_summary_{today_str}.csv'

    # 5. 集計結果を新しいCSVとして出力（文字化け防止のため utf-8-sig を指定）
    summary_df.to_csv(output_filename, index=False, encoding='utf-8-sig')

    # 6. ターミナルでの結果確認用出力
    print(f"\n✅ 未払金の集計・消込準備が完了しました！\n出力ファイル: {output_filename}\n")
    print("【集計結果プレビュー】")
    print(summary_df.to_string(index=False))

if __name__ == "__main__":
    main()