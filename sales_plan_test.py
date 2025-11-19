import pandas as pd
import requests
from msal import ConfidentialClientApplication
from datetime import datetime, timedelta
import numpy as np
import os
import tkinter as tk
from tkinter import filedialog, simpledialog
from openpyxl import load_workbook
from xlsxwriter.utility import xl_col_to_name
from openpyxl.styles import Font, Border, Side, PatternFill, Alignment

def proccess_by_sales(df):
    df["年月"] = pd.to_datetime(df["アサイン開始日"]).apply(lambda x: x.replace(day=1).strftime("%Y-%m"))
    df = df[["クライアント","プロジェクト番号","PJ名","PM名","統括PM名","氏名","年月","売上","人月"]]
    df_melted = df.melt(
        id_vars=["クライアント", "プロジェクト番号", "PJ名", "PM名", "統括PM名", "氏名", "年月"],
        value_vars=["売上", "人月"],
        var_name="分類",
        value_name="値"
    )
    df_melted = df_melted.sort_values(["クライアント", "PJ名", "年月", "氏名", "分類"], ascending=[True, True, True, True, True]).reset_index()
    df_melted["統括PM名"] = df_melted["統括PM名"].fillna("-")
    # duplicates = df_melted[df_melted.duplicated(subset=["プロジェクト番号", "クライアント", "PJ名", "PM名", "統括PM名", "氏名", "分類", "年月"], keep=False)]
    # print(duplicates)
    df_pivot = df_melted.pivot_table(
        index=["クライアント", "プロジェクト番号", "PJ名", "PM名", "統括PM名", "氏名", "分類"],
        columns="年月",
        values="値",
        aggfunc="sum"
    ).reset_index()
    df_pivot.columns.name = None
    date_range = pd.date_range(start="2024-11", end="2025-10", freq="MS").strftime("%Y-%m")

    for month in date_range:
        if month not in df_pivot.columns:
            df_pivot[month] = None

    fixed_columns = ["クライアント", "プロジェクト番号", "PJ名", "PM名", "統括PM名", "氏名", "分類"]
    sorted_columns = fixed_columns + sorted(date_range, key=lambda x: pd.to_datetime(x, format="%Y-%m"))
    df_pivot = df_pivot[sorted_columns]
    df_pivot["合計"] = ""

    return df_pivot

def proccess_client_unique(df):
    df = df.groupby("クライアント", as_index=False).agg({"PM名": lambda x: ", ".join(sorted(set(x)))})
    new_rows = pd.DataFrame({
        "クライアント": ["(新規)", "(新規)", "(新規)", "合計"],
    })
    
    df = pd.concat([df, new_rows], ignore_index=True)
    
    # print(len(df))
    # 10
    
    return df
    
def main():
    df = pd.read_csv(r"C:\scrayping_project\Dataverse-web-API\DORAGO_table\sales_plan_row.csv", encoding="utf-8-sig") 
    sales_staff = df["セールス名"].unique()
    # sales_staff = pd.DataFrame({"セールス名": "前田 航"})
    output_folder = "C:\scrayping_project\Dataverse-web-API\DORAGO_table\sales_plan"
    # output_file = os.path.join(output_folder, f"【{year_month}】_評価対象一覧_{today}.xlsx")    
    today = datetime.today().strftime('%Y%m%d')
    year_month = datetime.today().strftime('%Y-%m')
    
    # 現在の年月を取得
    today = datetime.today()
    current_month = today.month

    # 決算期の開始月（11月）
    fiscal_start_month = 11

    # 決算期の何か月目かを計算
    if current_month >= fiscal_start_month:
        fiscal_month = current_month - fiscal_start_month + 1
    else:
        fiscal_month = current_month + (12 - fiscal_start_month + 1)    
    
    today = datetime.today().strftime('%Y%m%d')
    
    for s in sales_staff:
        if s == "前田 航":
            print(f"{s}の処理を開始します。")
            df_ = df[df["セールス名"] == s]
            df_jisseki = df_[df_["アサインステータス(値)"] == 707970040]
            df_mikomi = df_[(df_["アサインステータス(値)"] != 707970040) & (df_["アサインステータス(値)"] != 707970020)]
            df_client_unique = proccess_client_unique(df_jisseki).replace([np.nan, np.inf, -np.inf], None)
            df_jisseki_by_s = proccess_by_sales(df_jisseki).replace([np.nan, np.inf, -np.inf], None)
            df_mikomi_by_s = proccess_by_sales(df_mikomi).replace([np.nan, np.inf, -np.inf], None)
            # print(len(df_jisseki_by_s))
            
            # Excelの作成
            print("Excelの作成を開始します")
            output_folder = r"C:\scrayping_project\Output\営業計画"
            output_file = os.path.join(output_folder, f"【{year_month}】_{s}_営業計画・目標入力用_{today}.xlsx")
            # print(output_file)
            with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:
            #     # ファイル設定
                workbook = writer.book
                
                # 計画・目標入力用シートの作成
                worksheet = workbook.add_worksheet("計画・目標入力用")
                worksheet.write(1, 1, "★シートの使い方")
                worksheet.write(2, 1, "・「計画・目標入力用」シートに各クライアントごとの計画値を記載　※4ヶ月目は目標値")
                worksheet.write(3, 1, "・人月欄は、売上計画を入力することで、各クライアントの平均単価に基づいて計算")
                worksheet.write(4, 1, "　個別に目標を定める場合は、関数をクリアして手入力をお願いします")
                worksheet.write(5, 1, "・本シート下部、「その他の目標」「達成のための戦略・方針」は自由記載")
                worksheet.write(6, 1, "・参照用として、DORAGOに登録済みの実績と見込を別シートに表示")
                worksheet.write(9, 1, "★クライアントごと計画・目標")
                worksheet.write(9, 5+fiscal_month, "↓計画を記載")
                worksheet.write(9, 8+fiscal_month, "↓目標を記載")
                worksheet.write((len(df_client_unique)-4)*4+11, 0, "新規開拓計画が")
                worksheet.write((len(df_client_unique)-4)*4+12, 0, "あれば記載↓")
                
                r = 11
                numbers = []
                headers = ["クライアント", "PM", "KGI", "分類", 45597, 45627, 45658, 45689, 45717, 45748, 45778, 45809, 45839, 45870, 45901, 45931,'合計', "平均単価(6期実績)"]
                for col_num, header in enumerate(headers, start=1):
                    worksheet.write(10, col_num, header)

                for row_num, row in enumerate(df_client_unique.itertuples(index=False), start=1):
                    # print(row_num) 
                    # 1 ~ 10
                    worksheet.write(r, 1, row[0])
                    worksheet.write(r, 2, row[1])
                    worksheet.write(r, 3, "売上")
                    worksheet.write(r+2, 3, "人月")
                    worksheet.write(r, 4, "計画/目標")
                    worksheet.write(r+1, 4, "実績")
                    worksheet.write(r+2, 4, "計画/目標")
                    worksheet.write(r+3, 4, "実績")

                    if row_num < len(df_client_unique): #合計欄以外
                        for i in range(5, 17):
                            if i < fiscal_month + 5: #今月まで実績
                                worksheet.write_formula(r+1, i, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(i+3)}4:{xl_col_to_name(i+3)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+1})")
                                worksheet.write_formula(r+3, i, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(i+3)}4:{xl_col_to_name(i+3)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+3})")
                            else: #その後、空白
                                worksheet.write_formula(r+2, i, f"={xl_col_to_name(i)}{r+1}/S{r+1}")

                        for j in range(4):
                            worksheet.write_formula(r+j, 17, f"=SUM(F{r+j+1}:Q{r+j+1})") # 合計欄
                        worksheet.write_formula(r, 18, f'=IFERROR(R{r+2}/R{r+4},"")') # 平均単価欄
                    
                    else: #合計欄
                        for i in range(5, 18):
                            for j in range(4):
                                worksheet.write_formula(r + j, i, f"=SUM({','.join(f'{xl_col_to_name(i)}{num+j+1}' for num in numbers)})")
                    
                    numbers.append(r)
                    r += 4
                
                worksheet.write(r+2, 1, "★その他の目標")
                worksheet.write(r+3, 1, "例)エンド比率を50％以上にする")
                worksheet.write(r+7, 1, "★達成のための戦略・方針")
                            
                # 実績内訳シートの作成
                worksheet = workbook.add_worksheet("(参照用)実績内訳")
                worksheet.write(1, 1, "★実績内訳")
                for col_num, header in enumerate(df_jisseki_by_s.columns):
                    worksheet.write(2, col_num+1, header)
                    
                for row_num, row in enumerate(df_jisseki_by_s.itertuples(index=False), start=3):
                    for col_num, value in enumerate(row):
                        worksheet.write(row_num, col_num+1, value)
                    worksheet.write_formula(row_num, 20, f"=SUM(I{row_num+1}:T{row_num+1})")

                # 見込内訳シートの作成
                worksheet = workbook.add_worksheet("(参照用)見込内訳")
                worksheet.write(1, 1, "★見込内訳")
                for col_num, header in enumerate(df_mikomi_by_s.columns):
                    worksheet.write(2, col_num+1, header)
                    
                for row_num, row in enumerate(df_mikomi_by_s.itertuples(index=False), start=3):
                    for col_num, value in enumerate(row):
                        worksheet.write(row_num, col_num+1, value)
                    worksheet.write_formula(row_num, 20, f"=SUM(I{row_num+1}:T{row_num+1})")

            # デザインの適用
            wb = load_workbook(output_file)
            normal_font = Font(name='メイリオ', size=11)
            bold_font = Font(name='メイリオ', size=11, bold=True)
            header_font = Font(name='メイリオ', size=11, color="F2F2F2", bold=True)
            grey_font = Font(name='メイリオ', color="AAAAAA", size=11)
            
            header_fill = PatternFill(fill_type='solid', fgColor='1F2C5C')
            client_fill = PatternFill(fill_type='solid', fgColor='A6C9EC')
            subinfo_fill = PatternFill(fill_type='solid', fgColor='DAE9F8')
            past_fill = PatternFill(fill_type='solid', fgColor='DEDDDD')
            plan_fill = PatternFill(fill_type='solid', fgColor='FFE9CC')
            goal_fill = PatternFill(fill_type='solid', fgColor='FFD499')
            
            white_thin = Side(border_style="thin", color="F2F2F2")
            black_thin = Side(border_style="thin", color="000000")
            grey_thin = Side(border_style="thin", color="A6A6A6")
            black_double = Side(border_style="double", color="000000")
            normal_border = Border(left=black_thin, right=black_thin, top=black_thin, bottom=black_thin)
            header_border = Border(left=black_thin, right=black_thin, top=white_thin, bottom=white_thin)
            data_border_top = Border(left=black_thin, right=black_thin, top=black_thin, bottom=grey_thin)
            data_border_middle = Border(left=black_thin, right=black_thin, top=grey_thin, bottom=grey_thin)
            data_border_bottom = Border(left=black_thin, right=black_thin, top=grey_thin, bottom=black_thin)
            sum_border = Border(left=black_thin, right=black_thin, top=black_double, bottom=grey_thin)
            
            left_align = Alignment(horizontal='left', vertical='center')
            right_align = Alignment(horizontal='right', vertical='center')
            
            ws = wb["計画・目標入力用"]
            
            # シート全体のフォントをメイリオに変更
            for row in range(1, r+20):
                for col in range(1, 20):
                    ws.cell(row=row, column=col).font = normal_font
            
            # 題名の太字化
            for i in [2, 10, r+3, r+8]:
                ws.cell(row=i, column=2).font = bold_font
            
            ws.cell(row=(len(df_client_unique)-4)*4+12, column=1).alignment = right_align
            ws.cell(row=(len(df_client_unique)-4)*4+13, column=1).alignment = right_align

            # ヘッダーデザインの適用
            for i in range(2, 20):
                cell = ws.cell(row=11, column=i)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = header_border
                cell.alignment = left_align
                if i >= 6 and i <= 17:
                    cell.number_format = 'yyyy"年"mm"月"'
                    cell.alignment = right_align
                    
            # データ部分のデザイン適用
            for num in numbers:
                ws.merge_cells(f"B{num+1}:B{num+4}")
                ws.merge_cells(f"C{num+1}:C{num+4}")
                ws.merge_cells(f"D{num+1}:D{num+2}")
                ws.merge_cells(f"D{num+3}:D{num+4}")
                ws.merge_cells(f"S{num+1}:S{num+4}")
                for i in range(2, 20):
                    for j in range(1, 5):
                        cell = ws.cell(row=num+j, column=i)
                        if i == 2:
                            cell.font = bold_font
                            cell.fill = client_fill
                            cell.border = normal_border
                            cell.alignment = left_align
                        elif i == 3:
                            # cell.font = normal_font
                            cell.fill = subinfo_fill
                            cell.border = normal_border
                            cell.alignment = left_align
                        elif i <= 5:
                            # cell.font = normal_font
                            cell.fill = subinfo_fill
                            cell.alignment = left_align
                            if j == 1:
                                cell.border = data_border_top
                            elif j == 4:
                                cell.border = data_border_bottom
                            else:
                                cell.border = data_border_middle
                        elif i <= 5 + fiscal_month:
                            # cell.font = normal_font
                            cell.fill = past_fill
                            cell.alignment = right_align
                            if j == 1:
                                cell.border = data_border_top
                                cell.number_format = "#,###"
                            elif j == 2:
                                cell.border = data_border_middle
                                cell.number_format = "#,###"
                            elif j == 3:
                                cell.border = data_border_middle
                                cell.number_format = "0.00"
                            elif j == 4:
                                cell.border = data_border_bottom
                                cell.number_format = "0.00"
                        elif i <= 8 + fiscal_month:
                            # cell.font = normal_font
                            cell.fill = plan_fill
                            cell.alignment = right_align
                            if j == 1:
                                cell.border = data_border_top
                                cell.number_format = "#,###"
                            elif j == 2:
                                cell.border = data_border_middle
                                cell.number_format = "#,###"
                            elif j == 3:
                                cell.border = data_border_middle
                                cell.number_format = "0.00"
                            elif j == 4:
                                cell.border = data_border_bottom
                                cell.number_format = "0.00"
                        elif i == 9 + fiscal_month:
                            # cell.font = normal_font
                            cell.fill = goal_fill
                            cell.alignment = right_align
                            if j == 1:
                                cell.border = data_border_top
                                cell.number_format = "#,###"
                            elif j == 2:
                                cell.border = data_border_middle
                                cell.number_format = "#,###"
                            elif j == 3:
                                cell.border = data_border_middle
                                cell.number_format = "0.00"
                            elif j == 4:
                                cell.border = data_border_bottom
                                cell.number_format = "0.00"
                        else:
                            # cell.font = normal_font
                            cell.alignment = right_align
                            if j == 1:
                                cell.border = data_border_top
                                cell.number_format = "#,###"
                            elif j == 2:
                                cell.border = data_border_middle
                                cell.number_format = "#,###"
                            elif j == 3:
                                cell.border = data_border_middle
                                cell.number_format = "0.00"
                            elif j == 4:
                                cell.border = data_border_bottom
                                cell.number_format = "0.00"
                                
                max_num = max(numbers)
                for i in range(2, 20):
                    cell = ws.cell(row=max_num+1, column=i)
                    cell.border = sum_border


            ws.column_dimensions["A"].width = 15
            ws.column_dimensions["B"].width = 15
            ws.column_dimensions["C"].width = 15
            ws.column_dimensions["D"].width = 8
            ws.column_dimensions["E"].width = 10
            for colname in ["F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S"]:
                ws.column_dimensions[colname].width = 14

            
            for ws_name, df in [("(参照用)実績内訳", df_jisseki_by_s), ("(参照用)見込内訳", df_mikomi_by_s)]:
                ws = wb[ws_name]
            
                # 題名の太字化
                ws.cell(row=2, column=2).font = bold_font
                for i in range(2, 22):
                    cell = ws.cell(row=3, column=i)
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.border = header_border
                    cell.alignment = left_align
                    if i >= 9 and i <= 20:
                        cell.number_format = 'yyyy"年"mm"月"'
                        cell.alignment = right_align
                        
                # データ部分のデザイン
                for i in range(4, len(df)+4):
                    for j in range(2, 22):
                        cell = ws.cell(row=i, column=j)
                        if j <= 8:
                            above_cell = ws.cell(row=i-1, column=j)
                            cell.font = normal_font
                            cell.border = normal_border
                            cell.alignment = left_align
                            if cell.value == above_cell.value:
                                cell.font = grey_font
                            else:
                                cell.font = normal_font
                        elif j <= 20:
                            cell.font = normal_font
                            cell.border = normal_border
                            cell.alignment = right_align
                            if i % 2 == 0:
                                cell.number_format = "0.00"
                            else:
                                cell.number_format = "#,###"
                        else:
                            cell.font = bold_font
                            cell.border = normal_border
                            cell.alignment = right_align
                            if i % 2 == 0:
                                cell.number_format = "0.00"
                            else:
                                cell.number_format = "#,###"
                                
                ws.column_dimensions["A"].width = 4
                ws.column_dimensions["B"].width = 15
                ws.column_dimensions["C"].width = 16
                ws.column_dimensions["D"].width = 93
                ws.column_dimensions["E"].width = 13
                ws.column_dimensions["F"].width = 13
                ws.column_dimensions["G"].width = 13
                ws.column_dimensions["H"].width = 5
                ws.column_dimensions["U"].width = 13
                for colname in ["I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T"]:
                    ws.column_dimensions[colname].width = 11
                
            wb.save(output_file)
            
            #     header_format = workbook.add_format({
            #         "bold": True, "bg_color": "#002060", "font_color": "white",
            #         "font_name": "メイリオ", "align": "center", "valign": "vcenter", "border": 1,
            #         "border_color": "white"
            #     })
            #     header_format_highlight = workbook.add_format({
            #         "bold": True, "bg_color": "#F79646", "font_color": "white",
            #         "font_name": "メイリオ", "align": "left", "valign": "vcenter", "border": 1,
            #         "border_color": "white"
            #     })
            #     client_format = workbook.add_format({
            #         "bold": True, "bg_color": "#A6C9EC",
            #         "font_name": "メイリオ", "align": "left", "valign": "vcenter", "border": 1,
            #     })
            #     sub_format = workbook.add_format({
            #         "bg_color": "#DAE9F8", 
            #         "font_name": "メイリオ", "align": "left", "valign": "vcenter", "border": 1,
            #     })
            #     data_format = workbook.add_format({
            #         "font_name": "メイリオ", "align": "right", "valign": "vcenter", "border": 1
            #     })
            #     text_format = workbook.add_format({
            #         "font_name": "メイリオ", "font_size": 11
            #     })
            #     text_format_bold = workbook.add_format({
            #         "bold": True, "font_name": "メイリオ", "font_size": 11
            #     })
            #     date_format = workbook.add_format({
            #         "font_name": "メイリオ", "align": "right", "valign": "vcenter", "border": 1,
            #         "num_format": "yyyy/m/d"
            #     })
            #     num_format = workbook.add_format({
            #         "font_name": "メイリオ", "align": "right", "valign": "vcenter", "border": 1,
            #         "num_format": "#,##0"
            #     })
                                               
            #     # 既存のクライアントの転記
            #     for row_num, row in enumerate(df_client_unique.itertuples(index=False), start=11):
            #         worksheet.write(r, 1, row[0], client_format)
            #         worksheet.write(r, 2, row[1], sub_format)
            #         worksheet.write(r, 3, "売上", sub_format)
            #         worksheet.write(r+2, 3, "人月", sub_format)
            #         worksheet.write(r, 4, "計画/目標", sub_format)
            #         worksheet.write(r+1, 4, "実績", sub_format)
            #         worksheet.write(r+2, 4, "計画/目標", sub_format)
            #         worksheet.write(r+3, 4, "実績", sub_format)
            #         for i in range(12):
            #             if i < fiscal_month: #今月まで実績
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write_formula(r+1, i+5, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(i+8)}4:{xl_col_to_name(i+8)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+1})", num_format)
            #                 worksheet.write(r+2, i+5, "", data_format)
            #                 worksheet.write_formula(r+3, i+5, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(i+8)}4:{xl_col_to_name(i+8)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+3})", num_format)
            #             elif i < fiscal_month + 3: #来月～3ヶ月計画
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", data_format)
            #                 worksheet.write_formula(r+2, i+5, f"={xl_col_to_name(i+5)}{r+1}/S{r+1}", data_format)
            #                 worksheet.write(r+3, i+5, "", data_format)
            #             elif i == fiscal_month + 3: #4ヶ月後、目標
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", data_format)
            #                 worksheet.write_formula(r+2, i+5, f"={xl_col_to_name(i+5)}{r+1}/S{r+1}", data_format)
            #                 worksheet.write(r+3, i+5, "", data_format)
            #             else: #その後、空白
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", data_format)
            #                 worksheet.write_formula(r+2, i+5, f"={xl_col_to_name(i+5)}{r+1}/S{r+1}", data_format)
            #                 worksheet.write(r+3, i+5, "", data_format)

            #         worksheet.write_formula(r, 17, f"=SUM(F{r+1}:Q{r+1})", data_format)
            #         worksheet.write_formula(r+1, 17, f"=SUM(F{r+2}:Q{r+2})", data_format)
            #         worksheet.write_formula(r+2, 17, f"=SUM(F{r+3}:Q{r+3})", data_format)
            #         worksheet.write_formula(r+3, 17, f"=SUM(F{r+4}:Q{r+4})", data_format)
            #         worksheet.write_formula(r, 18, f'=IFERROR(R{r+2}/R{r+4},"")', data_format)
                
            #         numbers.append(r)
            #         r += 4
                
            #     # 新規クライアントの記載
            #     for n in range(3):
            #         worksheet.write(r, 1, "(新規)", client_format)
            #         worksheet.write(r, 2, "", sub_format)
            #         worksheet.write(r, 3, "売上", sub_format)
            #         worksheet.write(r+2, 3, "人月", sub_format)
            #         worksheet.write(r, 4, "計画/目標", sub_format)
            #         worksheet.write(r+1, 4, "実績", sub_format)
            #         worksheet.write(r+2, 4, "計画/目標", sub_format)
            #         worksheet.write(r+3, 4, "実績", sub_format)
            #         for i in range(12):
            #             if i < fiscal_month: #今月まで実績
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", num_format)
            #                 worksheet.write(r+2, i+5, "", data_format)
            #                 worksheet.write(r+3, i+5, "", num_format)
            #             elif i < fiscal_month + 3: #来月～3ヶ月計画
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", data_format)
            #                 worksheet.write_formula(r+2, i+5, f"={xl_col_to_name(i+5)}{r+1}/S{r+1}", data_format)
            #                 worksheet.write(r+3, i+5, "", data_format)
            #             elif i == fiscal_month + 3: #4ヶ月後、目標
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", data_format)
            #                 worksheet.write_formula(r+2, i+5, f"={xl_col_to_name(i+5)}{r+1}/S{r+1}", data_format)
            #                 worksheet.write(r+3, i+5, "", data_format)
            #             else: #その後、空白
            #                 worksheet.write(r, i+5, "", data_format)
            #                 worksheet.write(r+1, i+5, "", data_format)
            #                 worksheet.write_formula(r+2, i+5, f"={xl_col_to_name(i+5)}{r+1}/S{r+1}", data_format)
            #                 worksheet.write(r+3, i+5, "", data_format)

            #         worksheet.write_formula(r, 17, f"=SUM(F{r+1}:Q{r+1})", data_format)
            #         worksheet.write_formula(r+1, 17, f"=SUM(F{r+2}:Q{r+2})", data_format)
            #         worksheet.write_formula(r+2, 17, f"=SUM(F{r+3}:Q{r+3})", data_format)
            #         worksheet.write_formula(r+3, 17, f"=SUM(F{r+4}:Q{r+4})", data_format)
            #         worksheet.write_formula(r, 18, f'=IFERROR(R{r+2}/R{r+4},"")', data_format)
                    
            #         numbers.append(r)
            #         r += 4

            #     # 合計欄の記載
            #     worksheet.write(r, 1, "合計", client_format)
            #     worksheet.write(r, 2, "", sub_format)
            #     worksheet.write(r, 3, "売上", sub_format)
            #     worksheet.write(r+2, 3, "人月", sub_format)
            #     worksheet.write(r, 4, "計画/目標", sub_format)
            #     worksheet.write(r+1, 4, "実績", sub_format)
            #     worksheet.write(r+2, 4, "計画/目標", sub_format)
            #     worksheet.write(r+3, 4, "実績", sub_format)
            #     for i in range(13):
            #         if i < fiscal_month: #今月まで実績
            #             worksheet.write_formula(r, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+1}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+1, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+2}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+2, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+3}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+3, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+4}' for num in numbers)})", data_format)
            #         elif i < fiscal_month + 3: #来月～3ヶ月計画
            #             worksheet.write_formula(r, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+1}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+1, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+2}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+2, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+3}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+3, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+4}' for num in numbers)})", data_format)
            #         elif i == fiscal_month + 3: #4ヶ月後、目標
            #             worksheet.write_formula(r, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+1}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+1, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+2}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+2, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+3}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+3, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+4}' for num in numbers)})", data_format)
            #         else: #その後、空白
            #             worksheet.write_formula(r, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+1}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+1, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+2}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+2, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+3}' for num in numbers)})", data_format)
            #             worksheet.write_formula(r+3, i+5, f"=SUM({','.join(f'{xl_col_to_name(i+5)}{num+4}' for num in numbers)})", data_format)
                
            #     worksheet.write_formula(r, 18, f'=IFERROR(R{r+2}/R{r+4},"")', data_format)
            #     numbers.append(r)
            #     # r += 4
                
            #     worksheet.write(r+6, 1, "★その他の目標", text_format_bold)
            #     worksheet.write(r+7, 1, "例)エンド比率を50％以上にする", text_format)
            #     worksheet.write(r+11, 1, "★達成のための戦略・方針", text_format_bold)
                
            #     # 実績内訳シートの作成
            #     worksheet = workbook.add_worksheet("(参照用)実績内訳")
            #     worksheet.write(1, 1, "★実績内訳", text_format_bold)
            #     for col_num, header in enumerate(df_jisseki_by_s.columns):
            #         worksheet.write(2, col_num+1, header, header_format)
                    
            #     for row_num, row in enumerate(df_jisseki_by_s.itertuples(index=False), start=3):
            #         for col_num, value in enumerate(row):
            #             worksheet.write(row_num, col_num+1, value, data_format)
            #         worksheet.write_formula(row_num, 20, f"=SUM(I{row_num+1}:T{row_num+1})", data_format)

            #     worksheet = workbook.add_worksheet("(参照用)見込内訳")
            #     worksheet.write(1, 1, "★見込内訳", text_format_bold)
            #     for col_num, header in enumerate(df_mikomi_by_s.columns):
            #         worksheet.write(2, col_num+1, header, header_format)
                    
            #     for row_num, row in enumerate(df_mikomi_by_s.itertuples(index=False), start=3):
            #         for col_num, value in enumerate(row):
            #             worksheet.write(row_num, col_num+1, value, data_format)
            #         worksheet.write_formula(row_num, 20, f"=SUM(I{row_num+1}:T{row_num+1})", data_format)
                
                
            # wb = load_workbook(output_file)
            # ws = wb["計画・目標入力用"]
            
            # grey_border_top = Border(
            #     left=Side(style="thin", color="000000"),
            #     right=Side(style="thin", color="000000"),
            #     top=Side(style="thin", color="000000"),
            #     bottom=Side(style="thin", color="A6A6A6"),
            # )
            # grey_border_middle = Border(
            #     left=Side(style="thin", color="000000"),
            #     right=Side(style="thin", color="000000"),
            #     top=Side(style="thin", color="A6A6A6"),
            #     bottom=Side(style="thin", color="A6A6A6"),
            # )
            # grey_border_bottom = Border(
            #     left=Side(style="thin", color="000000"),
            #     right=Side(style="thin", color="000000"),
            #     top=Side(style="thin", color="A6A6A6"),
            #     bottom=Side(style="thin", color="000000"),
            # )
            # double_border_top = Border(
            #     left=Side(style="thin", color="000000"),
            #     right=Side(style="thin", color="000000"),
            #     top=Side(style="double", color="000000"),
            #     bottom=Side(style="thin", color="A6A6A6"),
            # )
            # past_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
            # plan_fill = PatternFill(start_color="FBE2D5", end_color="FBE2D5", fill_type="solid")
            # goal_fill = PatternFill(start_color="F7C7AC", end_color="F7C7AC", fill_type="solid")

            # for num in numbers:
            #     ws.merge_cells(f"B{num+1}:B{num+4}")
            #     ws.merge_cells(f"C{num+1}:C{num+4}")
            #     ws.merge_cells(f"D{num+1}:D{num+2}")
            #     ws.merge_cells(f"D{num+3}:D{num+4}")
            #     ws.merge_cells(f"S{num+1}:S{num+4}")
            #     ws.cell(row=num+1, column=18).font = Font(bold=True, size=11, name="Meiryo")
            #     ws.cell(row=num+2, column=18).font = Font(bold=True, size=11, name="Meiryo")
            #     ws.cell(row=num+3, column=18).font = Font(bold=True, size=11, name="Meiryo")
            #     ws.cell(row=num+4, column=18).font = Font(bold=True, size=11, name="Meiryo")
            #     ws.cell(row=num+1, column=19).number_format = "#,##0"
            #     ws.cell(row=num+2, column=4).border = grey_border_top
            #     ws.cell(row=num+4, column=4).border = grey_border_bottom
            #     for col in range(4, 18):
            #         ws.cell(row=num+1, column=col+1).border = grey_border_top
            #         ws.cell(row=num+2, column=col+1).border = grey_border_middle
            #         ws.cell(row=num+3, column=col+1).border = grey_border_middle
            #         ws.cell(row=num+4, column=col+1).border = grey_border_bottom
            #         ws.cell(row=num+1, column=col+1).number_format = "#,##0"
            #         ws.cell(row=num+2, column=col+1).number_format = "#,##0"
            #         ws.cell(row=num+3, column=col+1).number_format = "0.00"
            #         ws.cell(row=num+4, column=col+1).number_format = "0.00"
            #         if col >= 5 and col - 4 <= fiscal_month:
            #             ws.cell(row=num+1, column=col+1).fill = past_fill
            #             ws.cell(row=num+2, column=col+1).fill = past_fill
            #             ws.cell(row=num+3, column=col+1).fill = past_fill
            #             ws.cell(row=num+4, column=col+1).fill = past_fill
            #         elif col >= 5 and col - 8 < fiscal_month:
            #             ws.cell(row=num+1, column=col+1).fill = plan_fill
            #             ws.cell(row=num+2, column=col+1).fill = plan_fill
            #             ws.cell(row=num+3, column=col+1).fill = plan_fill
            #             ws.cell(row=num+4, column=col+1).fill = plan_fill
            #         elif col >= 5 and col - 8 == fiscal_month:
            #             ws.cell(row=num+1, column=col+1).fill = goal_fill
            #             ws.cell(row=num+2, column=col+1).fill = goal_fill
            #             ws.cell(row=num+3, column=col+1).fill = goal_fill
            #             ws.cell(row=num+4, column=col+1).fill = goal_fill
            # for col in range(1, 18):
            #     ws.cell(row=r+1, column=col+1).border = double_border_top
            #     if col >= 6:
            #         ws.cell(row=r+1, column=col+1).font = Font(bold=True, size=11, name="Meiryo")
            #         ws.cell(row=r+2, column=col+1).font = Font(bold=True, size=11, name="Meiryo")
            #         ws.cell(row=r+3, column=col+1).font = Font(bold=True, size=11, name="Meiryo")
            #         ws.cell(row=r+4, column=col+1).font = Font(bold=True, size=11, name="Meiryo")
                
            # ws.column_dimensions["A"].width = 15
            # ws.column_dimensions["B"].width = 15
            # ws.column_dimensions["C"].width = 15
            # ws.column_dimensions["D"].width = 8
            # ws.column_dimensions["E"].width = 10
            # for colname in ["F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S"]:
            #     ws.column_dimensions[colname].width = 14
            
            # ws = wb["(参照用)実績内訳"]
            
            # normal_font = Font(name="Meiryo", size=11, color="000000")
            # normal_font_bold = Font(name="Meiryo", size=11, color="000000", bold=True)
            # grey_font = Font(name="Meiryo", size=11, color="AAAAAA")
            # left_align = Alignment(horizontal="left")
            
            # for r in range(3, len(df_jisseki_by_s)+2):
            #     for c in range(1, 20):
            #         cell = ws.cell(row=r, column=c)
            #         if c <= 7:
            #             above_cell = ws.cell(row=r - 1, column=c)
            #             cell.alignment = left_align
            #             if cell.value == above_cell.value:
            #                 cell.font = grey_font
            #             else:
            #                 cell.font = normal_font
            #         else:
            #             if ws.cell(row=r+1, column=8).value == "人月":
            #                 cell.number_format = "0.00"
            #             else:
            #                 cell.number_format = "#,##0"
            #             if c == 20:
            #                 cell.font = normal_font_bold
            
            # ws = wb["(参照用)見込内訳"]
            
            # for r in range(3, len(df_mikomi_by_s)+2):
            #     for c in range(1, 20):
            #         cell = ws.cell(row=r+1, column=c+1)
            #         if c <= 7:
            #             above_cell = ws.cell(row=r, column=c+1)
            #             cell.alignment = left_align
            #             if cell.value == above_cell.value:
            #                 cell.font = grey_font
            #             else:
            #                 cell.font = normal_font
            #         else:
            #             if ws.cell(row=r+1, column=7).value == "人月":
            #                 cell.number_format = "0.00"
            #             else:
            #                 cell.number_format = "#,##0"
            #             if c == 20:
            #                 cell.font = normal_font_bold
                
            # wb.save(output_file)

if __name__ == "__main__":
    main()