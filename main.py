import pandas as pd
import os
from datetime import datetime

df = pd.read_excel("建設ニュース変換テスト.xlsx")

columns = [
    "物件名・用途", "施主", "設計事務所", "施工会社",
    "建設予定地", "面積", "階数", "構造", "着工予定日", "完工予定日"
    ] 

def convert_rows(group):
    rows = []
    for _,row in group.iterrows():
        row1 = [
            row["物件名"],
            row["施主"],
            row["設計事務所"],
            row["施工会社"],
            "",
            row["面積"],
            row["階数"],
            row["構造"],
            row["着工予定日"],
            row["完工予定日"]
            ]
        row2 = [
            row["用途"],
            "",
            row["住所（設計事務所）"],
            row["住所（施工会社）"],
            row["建設予定地（都道府県）"]+row["建設予定地（市町村）"],
            "",
            "",
            "",
            "",
            ""
        ]
        
        rows.append(row1)
        rows.append(row2)
    return pd.DataFrame(rows,columns=columns)

def write_to_excel(output_df,pref):
    
    file_name = f"建設ニュース_{pref}.xlsx"
    sheet_name = datetime.now().strftime("%Y-%m-%d")
    
    if os.path.exists(file_name):
        with pd.ExcelWriter(
            file_name,
            mode="a",
            engine="openpyxl",
            if_sheet_exists="replace"
        ) as writer:
            output_df.to_excel(writer, sheet_name=sheet_name, index=False)
        print(f"{file_name}の{sheet_name}を更新しました")
    else :
        output_df.to_excel(file_name,sheet_name=sheet_name,index=False)
        print(f"{file_name}を新規作成しました")
                
#ここまでは関数の設定
     
#ここからが処理    
for pref,group in df.groupby("建設予定地（都道府県）"):
    output_df = convert_rows(group)
    write_to_excel(output_df,pref)
    