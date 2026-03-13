import pandas as pd

# Excelファイルを読み込む
df = pd.read_excel("sales.xlsx")

# 売上列を作る
df["売上"] = df["個数"] * df["単価"]

# 商品ごとの売上合計を集計する
summary = df.groupby("商品名", as_index=False)["売上"].sum()
# 日付ごとの売上合計
daily_summary = df.groupby("日付", as_index=False)["売上"].sum()
# 売上ランキング
ranking = summary.sort_values("売上", ascending=False)


# 合計売上を表示
total_sales = df["売上"].sum()
print("合計売上:", total_sales)

# 新しいExcelファイルに保存
with pd.ExcelWriter("summary.xlsx", engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name="元データ", index=False)
    summary.to_excel(writer, sheet_name="商品別売上", index=False)
    daily_summary.to_excel(writer, sheet_name="日付別売上", index=False)
    ranking.to_excel(writer, sheet_name="売上ランキング", index=False)
print("summary.xlsx を作成しました")