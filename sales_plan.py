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
import dotenv

dotenv.load_dotenv()


START_YEAR_MONTH = "2024-11"
END_YEAR_MONTH = "2026-10"

# START_YEAR_MONTHとEND_YEAR_MONTHの月数の差分を計算
start_date = pd.to_datetime(START_YEAR_MONTH)
end_date = pd.to_datetime(END_YEAR_MONTH)
month_diff = (end_date.year - start_date.year) * 12 + (end_date.month - start_date.month) + 1

# アクセストークン取得関数
def get_access_token(tenant_id, client_id, client_secret, resource):
    auth_app = ConfidentialClientApplication(
        client_id=client_id,
        client_credential=client_secret,
        authority=f"https://login.microsoftonline.com/{tenant_id}"
    )
    scopes = [f"{resource}/.default"]
    token_result = auth_app.acquire_token_for_client(scopes=scopes)
    if "access_token" not in token_result:
        raise Exception(f"アクセストークンの取得に失敗しました: {token_result.get('error_description')}")
    access_token = token_result["access_token"]
        
    return access_token

# def preproccess_operation(df_company, df_customer, df_project, df_assign, df_resource):
def preproccess_operation(df_company, df_customer, df_project, df_assign, df_resource, df_talent):
    # 選択肢定義
    status_options = pd.DataFrame({
        "Status": ['確度低(0～30%)', '確度中(31～60%)', '確度高(61～90%)', '決定見込(91～100%)', '候補リリース', 'アサイン決定'],
        "Value": [707970000, 707970003, 707970006, 707970009, 707970020, 707970040]
    })
    title_options = pd.DataFrame({
        "Title": ['P', 'AP', 'SM', 'M', 'SC', 'C', 'A'],
        "Value": [707970010, 707970020, 707970030, 707970040, 707970050, 707970060, 707970070]
    })
    
    # 不要なカラムの削除
    df_company = df_company[["cr818_companyid", "cr818_txt_company_name", "cr818_txt_company_name_short"]]
    df_customer = df_customer[["cr818_customersid", "_cr818_ref_company_name_short_value"]]
    df_project = df_project[[
        "cr818_project_managementid", "cr818_txt_project_id", "cr818_txt_previous_project_id", 
        "_cr818_ref_project_manager_v2_value", "_cr818_ref_manager_v2_value", "_cr818_ref_customer_name_value",
        "_cr818_ref_sales_staff_v2_value", "_cr818_ref_mentar_name_v2_value"
    ]]
    df_assign = df_assign[[
        "cr818_assignid", "cr818_ref_project_title", "_cr818_projectid_value", "_cr818_ref_resource_nama_jp_value", 
        "cr818_resource_kind", "cr818_dat_start_date", "cr818_dat_end_date", 
        "cr818_txt_assign_status", "cr818_num_assign_ratio_per", "cr818_num_rate",
    ]]
    df_resource = df_resource[["cr818_resourcesid", "cr818_sel_position", "cr818_txt_name_japanese"]]
    df_talent = df_talent[["cr818_talentid", "cr818_sel_position", "cr818_name_japanese"]]

    # dfをマージ
    df = df_assign.merge(df_project, left_on='_cr818_projectid_value', right_on='cr818_project_managementid', how='left') # アサインにプロジェクトをマージ
    df = df.merge(df_customer, left_on='_cr818_ref_customer_name_value', right_on='cr818_customersid', how='left') # 顧客をマージ
    df = df.merge(df_company, left_on='_cr818_ref_company_name_short_value', right_on='cr818_companyid', how='left') # 会社名をマージ
    df = df.merge(df_resource, left_on='_cr818_ref_resource_nama_jp_value', right_on='cr818_resourcesid', how='left', suffixes=['', '_consultant']) # 氏名をマージ
    df = df.merge(df_talent, left_on='_cr818_ref_project_manager_v2_value', right_on='cr818_talentid', how='left', suffixes=['', '_PM']) # PMをマージ
    df = df.merge(df_talent, left_on='_cr818_ref_manager_v2_value', right_on='cr818_talentid', how='left', suffixes=['', '_manager']) # 統括PMをマージ
    df = df.merge(df_talent, left_on='_cr818_ref_sales_staff_v2_value', right_on='cr818_talentid', how='left', suffixes=['', '_sales']) # セールスをマージ
    df = df.merge(df_talent, left_on='_cr818_ref_mentar_name_v2_value', right_on='cr818_talentid', how='left', suffixes=['', '_mentar']) # メンターをマージ
    # df = df.merge(df_resource, left_on='_cr818_ref_project_manager_value', right_on='cr818_resourcesid', how='left', suffixes=['', '_PM']) # PMをマージ
    # df = df.merge(df_resource, left_on='_cr818_ref_manager_value', right_on='cr818_resourcesid', how='left', suffixes=['', '_manager']) # 統括PMをマージ
    # df = df.merge(df_resource, left_on='_cr818_ref_sales_staff_value', right_on='cr818_resourcesid', how='left', suffixes=['', '_sales']) # セールスをマージ
    # df = df.merge(df_resource, left_on='_cr818_ref_mentar_name_value', right_on='cr818_resourcesid', how='left', suffixes=['', '_mentar']) # メンターをマージ
    df = df.merge(title_options, left_on='cr818_sel_position', right_on='Value', how='left') # 役職をマージ(氏名)
    df = df.merge(status_options, left_on='cr818_txt_assign_status', right_on='Value', how='left') # ステータスをマージ
    
    # 必要なカラムのみを残す
    df = pd.DataFrame(df[[
        "cr818_txt_project_id",
        "cr818_txt_company_name_short",
        "cr818_ref_project_title",
        "cr818_name_japanese",
        "cr818_name_japanese_manager",
        "cr818_txt_name_japanese", 
#        "Title",
        "cr818_num_rate",
        "cr818_num_assign_ratio_per",
        "cr818_name_japanese_sales",
        "cr818_name_japanese_mentar",
        "cr818_resource_kind",
        "cr818_dat_start_date",
        "cr818_dat_end_date",
        "cr818_txt_assign_status",
        "Status",
    ]])
    df = df.rename(columns={
        "cr818_txt_project_id": "プロジェクト番号",
        "cr818_txt_company_name_short": "クライアント",
        "cr818_ref_project_title": "PJ名",
        "cr818_name_japanese": "PM名",
        "cr818_name_japanese_manager": "統括PM名",
        "cr818_txt_name_japanese": "氏名", 
#        "Title": "役職",
        "cr818_num_rate": "売上",
        "cr818_num_assign_ratio_per": "人月",
        "cr818_name_japanese_sales": "セールス名",
        "cr818_name_japanese_mentar": "メンター名",
        "cr818_resource_kind": "リソース区分(値)",
        "cr818_dat_start_date": "アサイン開始日",
        "cr818_dat_end_date": "アサイン終了日",
        "cr818_txt_assign_status": "アサインステータス(値)",
        "Status": "アサインステータス",
    })

    # df = df[df["アサインステータス(値)"] == 707970040]
    
    # df_project = df_project[["cr818_txt_project_id", "cr818_txt_previous_project_id"]]
    # df_project = df_project.rename(columns={
    #     "cr818_txt_project_id": "プロジェクト番号",
    #     "cr818_txt_previous_project_id": "前プロジェクト番号",
    # })
    # df_project["最初のプロジェクト番号"] = assign_root_project(df_project)
    # df = pd.merge(df, df_project, on='プロジェクト番号', how='left')

    # 名前の"_"以前を抽出
    df["PM名"] = df["PM名"].str.split("_").str[0]
    df["統括PM名"] = df["統括PM名"].str.split("_").str[0]
    df["セールス名"] = df["セールス名"].str.split("_").str[0]
    df["メンター名"] = df["メンター名"].str.split("_").str[0]
    df["氏名"] = df["氏名"].str.split("_").str[0]
    df["人月"] = df["人月"] / 100
    # df["キー"] = df["最初のプロジェクト番号"].astype(str) + "_" + df["氏名"]
    # df['アサイン開始日'] = pd.to_datetime(df['アサイン開始日'])
    # df['アサイン終了日'] = pd.to_datetime(df['アサイン終了日'])
    # df["アサイン開始日"] = df["アサイン開始日"].dt.strftime("%Y/%m/%d")
    # df["アサイン終了日"] = df["アサイン終了日"].dt.strftime("%Y/%m/%d")    
    df["アサイン開始日"] = pd.to_datetime(df["アサイン開始日"])
    df = df[df["アサイン開始日"] >= pd.to_datetime("2024-11-01")]
    
    return df

def proccess_by_sales(df):
    df["年月"] = pd.to_datetime(df["アサイン開始日"]).apply(lambda x: x.replace(day=1).strftime("%Y-%m"))
    df = df[["クライアント","プロジェクト番号","PJ名","PM名","統括PM名","氏名","年月","売上","人月"]]
    df_melted = df.melt(
        id_vars=["クライアント", "プロジェクト番号", "PJ名", "PM名", "統括PM名", "氏名", "年月"],
        value_vars=["売上", "人月"],
        var_name="分類",
        value_name="値"
    )
    df_melted = df_melted.sort_values(["クライアント", "PJ名", "年月", "氏名", "分類"]).reset_index()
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
    date_range = pd.date_range(start=START_YEAR_MONTH, end=END_YEAR_MONTH, freq="MS").strftime("%Y-%m")

    for month in date_range:
        if month not in df_pivot.columns:
            df_pivot[month] = None

    fixed_columns = ["クライアント", "プロジェクト番号", "PJ名", "PM名", "統括PM名", "氏名", "分類"]
    sorted_columns = fixed_columns + sorted(date_range, key=lambda x: pd.to_datetime(x, format="%Y-%m"))
    df_pivot = df_pivot[sorted_columns]
    df_pivot["合計"] = ""

    return df_pivot

def proccess_client_unique(df):
    df_grouped = df.groupby("クライアント", as_index=False).agg({
        "PM名": lambda x: ", ".join(sorted(set([str(v) for v in x if pd.notnull(v) and isinstance(v, str)])))
    })
    new_rows = pd.DataFrame({
        "クライアント": ["(新規)", "(新規)", "(新規)", "合計"],
    })
    df_grouped = pd.concat([df_grouped, new_rows], ignore_index=True)
    df_grouped["row_number"] = pd.Series([11 + 4 * i for i in range(len(df_grouped))], dtype="int")
    return df_grouped

def main():
    # ----------------------------------------------------
    # 1. DORAGOからデータの取得
    # ----------------------------------------------------
    tenant_id = os.environ.get("TENANT_ID")
    client_id = os.environ.get("CLIENT_ID")
    client_secret = os.environ.get("CLIENT_SECRET")
#    resource = "https://org517c8b58.crm7.dynamics.com"  # 環境[開発環境R]
    resource = "https://orgb62ca424.crm7.dynamics.com"  # 環境[社内システム]

    access_token = get_access_token(tenant_id, client_id, client_secret, resource)

    base_url = f"{resource}/api/data/v9.2/"
    headers = {
        "Authorization": f"Bearer {access_token}",
        "OData-MaxVersion": "4.0",
        "OData-Version": "4.0",
        "Accept": "application/json"
    }

    # 会社管理の取得
    table_name = "cr818_companies"
    response = requests.get(f"{base_url}/{table_name}", headers=headers)
    df_company = pd.DataFrame(response.json().get("value", []))
    
    # 顧客管理の取得
    table_name = "cr818_customerses"
    response = requests.get(f"{base_url}/{table_name}", headers=headers)
    df_customer = pd.DataFrame(response.json().get("value", []))
    
    # プロジェクト管理の取得
    table_name = "cr818_project_managements"
    filter_query = "cr818_dat_end_date ge 2024-10-01"
    response = requests.get(f"{base_url}/{table_name}?$filter={filter_query}", headers=headers)
    df_project = pd.DataFrame(response.json().get("value", []))
    
    # アサイン管理の取得
    table_name = "cr818_assigns"
    df_assign = []
    url = f"{base_url}/{table_name}"
    while url:
        response = requests.get(url, headers=headers)
        data = response.json()
        df_assign.extend(data.get('value', []))
        url = data.get('@odata.nextLink')
        
    df_assign = pd.DataFrame(df_assign)
    
    # リソース管理の取得
    table_name = "cr818_resourceses"
    response = requests.get(f"{base_url}/{table_name}", headers=headers)
    df_resource = pd.DataFrame(response.json().get("value", []))
    
    # タレント管理の取得
    table_name = "cr818_talents"
    response = requests.get(f"{base_url}/{table_name}", headers=headers)
    df_talent = pd.DataFrame(response.json().get("value", []))
    
    print("DORAGOからデータの取得が完了しました")

    # ----------------------------------------------------
    # 2. データの前処理
    # ----------------------------------------------------
    print("データの前処理を開始します")
    df = preproccess_operation(df_company, df_customer, df_project, df_assign, df_resource, df_talent)
    print("データの前処理が完了しました")
    
    df.to_csv(r"C:\scrayping_project\Dataverse-web-API\DORAGO_handler\DORAGO_table\sales_plan_row.csv", index=False, encoding="utf-8-sig") 
    # df = pd.read_csv(r"C:\scrayping_project\Dataverse-web-API\DORAGO_handler\DORAGO_table\sales_plan_row.csv", encoding="utf-8-sig") 
    sales_staff = df["セールス名"].unique()
    output_folder = "C:\scrayping_project\Dataverse-web-API\DORAGO_handler\DORAGO_table\sales_plan"
    year_month = datetime.today().strftime('%Y-%m') # 例：'25-11'
    
    # 現在の年月を取得
    today = datetime.today()
    current_year_month = today.strftime('%Y-%m')
    
    # START_YEAR_MONTHから何か月目かを計算
    start_date = pd.to_datetime(START_YEAR_MONTH)
    current_date = pd.to_datetime(current_year_month)
    fiscal_month = (current_date.year - start_date.year) * 12 + (current_date.month - start_date.month) + 1
    
    # 例: START_YEAR_MONTH=2024-11, current=2025-11 の場合: fiscal_month = 13
    
    today = datetime.today().strftime('%Y%m%d') # 例：'20251101'

    # ----------------------------------------------------
    # 3. セールスごとの営業計画Excelの作成
    # ----------------------------------------------------
    for s in sales_staff:
        if s in ["劉 弘康", "佐藤 良", "阪上 真一", "土屋 崇行", "佐藤 慶一", "川﨑 和実", "谷本 護（プロパ）", "古谷 敦史", "岡村 悠作", "西村 拓也"]:
            continue
        
        print(f"{s}の処理を開始します。")
        # print(df)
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
            # 2～7行目(Excel上は3～8行目)をグループ化して非表示
            worksheet.set_row(2, None, None, {'level': 1, 'hidden': True})
            worksheet.set_row(3, None, None, {'level': 1, 'hidden': True})
            worksheet.set_row(4, None, None, {'level': 1, 'hidden': True})
            worksheet.set_row(5, None, None, {'level': 1, 'hidden': True})
            worksheet.set_row(6, None, None, {'level': 1, 'hidden': True})
            worksheet.set_row(7, None, None, {'level': 1, 'hidden': True})
            # F12セルでウィンドウ枠を固定
            worksheet.freeze_panes(11, 5)

            worksheet.write(9, 1, "★クライアントごと計画・目標")
            worksheet.write(9, 5+fiscal_month, "↓計画を記載")
            worksheet.write(9, 8+fiscal_month, "↓目標を記載")
            worksheet.write((len(df_client_unique)-4)*4+11, 0, "新規開拓計画が")
            worksheet.write((len(df_client_unique)-4)*4+12, 0, "あれば記載↓")
            
            r = 11
            numbers = []
            # 2024/11～2025/12のExcelシリアル値を生成
            date_range = pd.date_range(start=START_YEAR_MONTH, end=END_YEAR_MONTH, freq="MS")
            excel_serials = [(dt - pd.Timestamp('1899-12-30')).days for dt in date_range]
            # excel_serialsの最初の12個の後に「6期合計」、その後の12個の後に「7期合計」を挿入
            headers = ["クライアント", "PM", "KGI", "分類"] + excel_serials[:12] + ['6期合計'] + excel_serials[12:] + ['7期合計', "平均単価(7期実績)"]
            print(len(excel_serials))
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
                    for i in range(5, 6+len(excel_serials)):
                        # S列（18列目）以降は参照列をi+4、それ以前はi+3
                        ref_col_offset = i+2 if i >= 18 else i+3
                        if i < fiscal_month + 5: #今月まで実績
                            worksheet.write_formula(r+1, i, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(ref_col_offset)}4:{xl_col_to_name(ref_col_offset)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+1})")
                            worksheet.write_formula(r+3, i, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(ref_col_offset)}4:{xl_col_to_name(ref_col_offset)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+3})")
                        else: #その後、空白
                            worksheet.write_formula(r+2, i, f"=IFERROR({xl_col_to_name(i)}{r+1}/U{r+1},0)")
                            worksheet.write_formula(r+1, i, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(ref_col_offset)}4:{xl_col_to_name(ref_col_offset)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+1})")
                            worksheet.write_formula(r+3, i, f"=SUMIFS('(参照用)実績内訳'!{xl_col_to_name(ref_col_offset)}4:{xl_col_to_name(ref_col_offset)}{len(df_jisseki_by_s)+3},'(参照用)実績内訳'!B4:B{len(df_jisseki_by_s)+3},B{r+1},'(参照用)実績内訳'!H4:H{len(df_jisseki_by_s)+3},D{r+3})")

                    # F～Q列の合計を17列目（R列）に配置
                    # for j in range(4):
                    #     worksheet.write_formula(r+j, 17, f"=SUM({xl_col_to_name(5)}{r+j+1}:{xl_col_to_name(16)}{r+j+1})")
                    
                    sum_col_1 = 17
                    sum_col_2 = 30
                    for j in range(4):
                        worksheet.write_formula(r+j, sum_col_1, f"=SUM(F{r+j+1}:Q{r+j+1})")
                        worksheet.write_formula(r+j, sum_col_2, f"=SUM(S{r+j+1}:AD{r+j+1})")
                    worksheet.write_formula(r, sum_col_2+1, f'=IFERROR({xl_col_to_name(sum_col_2)}{r+2}/{xl_col_to_name(sum_col_2)}{r+4},"")')
                else: #合計欄
                    for i in range(5, 5+len(excel_serials)+2):
                        for j in range(4):
                            worksheet.write_formula(r + j, i, f"=SUM({','.join(f'{xl_col_to_name(i)}{num+j+1}' for num in numbers)})")
                
                numbers.append(r)
                r += 4
            
            worksheet.write(r+2, 1, "★その他の目標")
            worksheet.write(r+3, 1, "例)エンド比率を50％以上にする")
            worksheet.write(r+7, 1, "★達成のための戦略・方針")


            # 調達依頼一覧表の作成
            worksheet = workbook.add_worksheet("調達依頼一覧表")
            worksheet.write(1, 1, "※「計画・目標入力用」シートの人月を参照")
            
            # 人月参照部分の作成
            start = pd.Timestamp(f'{current_year_month}-01')
            dates = [(start + pd.DateOffset(months=n)).strftime('%Y/%m') for n in range(1, 5)]
            headers = ["No", "クライアント"] + dates
            for col_num, header in enumerate(headers, start=1):
                worksheet.write(2, col_num, header)
            
            for row_num, row in enumerate(df_client_unique.itertuples(index=False), start=3):
                worksheet.write(row_num, 1, row_num-2)
                worksheet.write(row_num, 2, row[0])
                worksheet.write_formula(row_num, 3, f"=計画・目標入力用!{xl_col_to_name(fiscal_month+4)}{row[2]+3}")
                worksheet.write_formula(row_num, 4, f"=計画・目標入力用!{xl_col_to_name(fiscal_month+5)}{row[2]+3}")
                worksheet.write_formula(row_num, 5, f"=計画・目標入力用!{xl_col_to_name(fiscal_month+6)}{row[2]+3}")
                worksheet.write_formula(row_num, 6, f"=計画・目標入力用!{xl_col_to_name(fiscal_month+7)}{row[2]+3}")
            
            # 合計欄
            worksheet.write(len(df_client_unique)+3, 1, "計")
            worksheet.write(len(df_client_unique)+3, 2, "")
            worksheet.write_formula(len(df_client_unique)+3, 3, f'=SUM(D4:D{len(df_client_unique)+2})')
            worksheet.write_formula(len(df_client_unique)+3, 4, f'=SUM(E4:E{len(df_client_unique)+2})')
            worksheet.write_formula(len(df_client_unique)+3, 5, f'=SUM(F4:F{len(df_client_unique)+2})')
            worksheet.write_formula(len(df_client_unique)+3, 6, f'=SUM(G4:G{len(df_client_unique)+2})')

            # 依頼表部分の作成
            worksheet.write(len(df_client_unique)+5, 1, "【人材調達依頼表】")
            headers = ["No", "記載日", "セールス氏名", "計上予定月", "依頼人数", "依頼人月", "必須情報", "", "", "", "", "", "", "", "", "", "", "", "尚可情報"]
            subheaders = [
                "クライアント", "必須スキル", "案件テーマ", "案件フェーズ", "出社頻度", "開始予定日", 
                "終了予定日", "稼働率", "(プロパ)職位", "(プロパ)予定チャージ額", "(外部)公開する案件名", 
                "(外部)STCからの払い", "案件概要", "候補者の担当業務", "備考・その他"
            ]
            samples = [
                "例)", "2025/4/4", "前田 航", "2025/05", "1名", "0.5人月", "NEC",
                "新規事業の立案経験", "新規事業", "上流", "基リモート+週●日▲出社\n（▲は最寄もしくは市区）",
                "2025/6/1", "2025/8/1", "50%", "SMクラス", "350万", "新規事業の事業計画作成支援",
                "～150万", "顧客の新規事業の実現案をアウトプットし、\n事業計画の作成までを支援する案件",
                "ドキュメントの作成、\n議事録の作成", "出社頻度欄に関して、初日のPC受取やセットアップ\nに関してはカウントを除くものとする"
            ]
            for col_num, header in enumerate(headers, start=1):
                worksheet.write(len(df_client_unique)+6, col_num, header)
            
            for col_num, header in enumerate(subheaders, start=7):
                worksheet.write(len(df_client_unique)+7, col_num, header)
            # 記入例の記載
            for col_num, sample in enumerate(samples, start=1):
                worksheet.write(len(df_client_unique)+8, col_num, sample)
            
            for m in range(1, 51):
                worksheet.write(m+len(df_client_unique)+9, 1, m)
            
            # 実績内訳シートの作成
            worksheet = workbook.add_worksheet("(参照用)実績内訳")
            worksheet.write(1, 1, "★実績内訳")
            for col_num, header in enumerate(df_jisseki_by_s.columns):
                worksheet.write(2, col_num+1, header)
                
            for row_num, row in enumerate(df_jisseki_by_s.itertuples(index=False), start=3):
                for col_num, value in enumerate(row):
                    worksheet.write(row_num, col_num+1, value)
                worksheet.write_formula(row_num, 32, f"=SUM(I{row_num+1}:AF{row_num+1})")

            # 見込内訳シートの作成
            worksheet = workbook.add_worksheet("(参照用)見込内訳")
            worksheet.write(1, 1, "★見込内訳")
            for col_num, header in enumerate(df_mikomi_by_s.columns):
                worksheet.write(2, col_num+1, header)
                
            for row_num, row in enumerate(df_mikomi_by_s.itertuples(index=False), start=3):
                for col_num, value in enumerate(row):
                    worksheet.write(row_num, col_num+1, value)
                worksheet.write_formula(row_num, 32, f"=SUM(I{row_num+1}:AF{row_num+1})")

        # デザインの適用
        wb = load_workbook(output_file)
        normal_font = Font(name='メイリオ', size=11)
        bold_font = Font(name='メイリオ', size=11, bold=True)
        header_font = Font(name='メイリオ', size=11, color="F2F2F2", bold=True)
        subheader_font = Font(name='メイリオ', size=10, color="F2F2F2")
        grey_font = Font(name='メイリオ', color="AAAAAA", size=11)
        
        header_fill = PatternFill(fill_type='solid', fgColor='1F2C5C')
        subheader_fill = PatternFill(fill_type='solid', fgColor='586089')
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
        
        left_align = Alignment(horizontal='left', vertical='center',wrap_text=True)
        right_align = Alignment(horizontal='right', vertical='center')
        
        ws = wb["計画・目標入力用"]
        
        # シート全体のフォントをメイリオに変更
        for row in range(1, r+20):
            for col in range(1, month_diff+9):
                ws.cell(row=row, column=col).font = normal_font
        
        # 題名の太字化
        for i in [2, 10, r+3, r+8]:
            ws.cell(row=i, column=2).font = bold_font
        
        ws.cell(row=(len(df_client_unique)-4)*4+12, column=1).alignment = right_align
        ws.cell(row=(len(df_client_unique)-4)*4+13, column=1).alignment = right_align

        # ヘッダーデザインの適用
        for i in range(2, month_diff+9):
            cell = ws.cell(row=11, column=i)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = left_align
            if i >= 6 and i <= month_diff+7:
                cell.number_format = 'yyyy"年"mm"月"'
                cell.alignment = right_align
            elif i == 18:  # 合計(F～Q)列は左揃え
                cell.alignment = left_align
                
        # データ部分のデザイン適用
        for num in numbers:
            ws.merge_cells(f"B{num+1}:B{num+4}")
            ws.merge_cells(f"C{num+1}:C{num+4}")
            ws.merge_cells(f"D{num+1}:D{num+2}")
            ws.merge_cells(f"D{num+3}:D{num+4}")
            ws.merge_cells(f"{xl_col_to_name(month_diff+7)}{num+1}:{xl_col_to_name(month_diff+7)}{num+4}")
            for i in range(2, month_diff+9):
                for j in range(1, 5):
                    cell = ws.cell(row=num+j, column=i)
                    if i == 2:
                        cell.font = bold_font
                        cell.fill = client_fill
                        cell.border = normal_border
                        cell.alignment = left_align
                    elif i == 3:
                        cell.fill = subinfo_fill
                        cell.border = normal_border
                        cell.alignment = left_align
                    elif i <= 5:
                        cell.fill = subinfo_fill
                        cell.alignment = left_align
                        if j == 1:
                            cell.border = data_border_top
                        elif j == 4:
                            cell.border = data_border_bottom
                        else:
                            cell.border = data_border_middle
                    elif i <= 6 + fiscal_month:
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
                    elif i <= 9 + fiscal_month:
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
                    elif i == 10 + fiscal_month:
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
                    elif i == 18:  # 合計(F～Q)列
                        cell.font = bold_font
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
                    elif i == month_diff+6:  # 合計列（元のAD列→AE列）
                        cell.font = bold_font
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
            for i in range(2, month_diff+8):
                cell = ws.cell(row=max_num+1, column=i)
                cell.border = sum_border


        ws.column_dimensions["A"].width = 15
        ws.column_dimensions["B"].width = 15
        ws.column_dimensions["C"].width = 15
        ws.column_dimensions["D"].width = 8
        ws.column_dimensions["E"].width = 10
        for colname in [
            "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", 
            "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD", "AE", "AF"
        ]:
            ws.column_dimensions[colname].width = 14
            
        # F～Q列（5～16列目）を非表示
        # worksheet.set_row(2, None, None, {'level': 1, 'hidden': True})
        for col in range(5, 17):
            worksheet.set_column(col, col, None, None, {'level': 1, 'hidden': True})
        ws.sheet_view.showGridLines = False

        # 調達依頼一覧シートのデザイン適用
        ws = wb["調達依頼一覧表"]
 
        # シート全体のフォントをメイリオに変更
        for row in range(1, r+20):
            for col in range(1, 20):
                ws.cell(row=row, column=col).font = normal_font
        
        # 題名の太字化
        ws.cell(row=(len(df_client_unique)+6), column=2).font = bold_font
        
        # 参照部分のヘッダーデザインの適用
        for i in range(2, 8):
            cell = ws.cell(row=3, column=i)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = left_align
            if i >= 4:
                cell.alignment = right_align
        
        # 参照部分のデータデザインの適用
        for i in range(4, len(df_client_unique)+5):
            for j in range(2, 8):
                cell = ws.cell(row=i, column=j)
                cell.font = normal_font
                cell.border = normal_border
                if j >= 4:
                    cell.alignment = right_align
                    cell.number_format = "0.00"
        # 合計欄
        for j in range(2, 8):
            cell = ws.cell(row=len(df_client_unique)+4, column=j)
            cell.font = bold_font
        
        # 調達依頼一覧表のデザイン
        # セルのマージ
        client_amount = len(df_client_unique)
        ws.merge_cells(f"B{client_amount+7}:B{client_amount+8}")
        ws.merge_cells(f"C{client_amount+7}:C{client_amount+8}")
        ws.merge_cells(f"D{client_amount+7}:D{client_amount+8}")
        ws.merge_cells(f"E{client_amount+7}:E{client_amount+8}")
        ws.merge_cells(f"F{client_amount+7}:F{client_amount+8}")
        ws.merge_cells(f"G{client_amount+7}:G{client_amount+8}")
        ws.merge_cells(f"H{client_amount+7}:S{client_amount+7}")
        ws.merge_cells(f"T{client_amount+7}:V{client_amount+7}")
        
        for j in range(2, 23):
            cell = ws.cell(row=client_amount+7, column=j)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = left_align
        
        for j in range(2, 23):
            cell = ws.cell(row=client_amount+8, column=j)
            cell.font = header_font
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = left_align
            if j >= 8:
                cell.fill = subheader_fill
                cell.font = subheader_font
        
        for i in range(1, 52):
            for j in range(2, 23):
                cell = ws.cell(row=client_amount+i+8, column=j)
                cell.font = normal_font
                cell.border = normal_border
                cell.alignment = Alignment(wrap_text=True)
                cell.alignment = left_align

        ws.column_dimensions["A"].width = 3
        ws.column_dimensions["B"].width = 4
        for colname in ["C", "D", "E", "F", "G"]:
            ws.column_dimensions[colname].width = 13
        for colname in ["H", "I", "J", "K"]:
            ws.column_dimensions[colname].width = 22
        ws.column_dimensions["L"].width = 25
        for colname in ["M", "N", "O", "P"]:
            ws.column_dimensions[colname].width = 11
        ws.column_dimensions["Q"].width = 20
        ws.column_dimensions["R"].width = 27
        ws.column_dimensions["S"].width = 19
        ws.column_dimensions["T"].width = 38
        ws.column_dimensions["U"].width = 20
        ws.column_dimensions["V"].width = 45
        
        ws.row_dimensions[client_amount+8].height = 27        
        for i in range(1, 52):
            ws.row_dimensions[client_amount+i+8].height = 35
            
        ws.sheet_view.showGridLines = False
            
        for ws_name, ws_data in [("(参照用)実績内訳", df_jisseki_by_s), ("(参照用)見込内訳", df_mikomi_by_s)]:
            ws = wb[ws_name]
        
            # 題名の太字化
            ws.cell(row=2, column=2).font = bold_font
            for i in range(2, month_diff+10):
                cell = ws.cell(row=3, column=i)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = header_border
                cell.alignment = left_align
                if i >= 9 and i <= 22:
                    cell.number_format = 'yyyy"年"mm"月"'
                    cell.alignment = right_align
                    
            # データ部分のデザイン
            for i in range(4, len(ws_data)+4):
                for j in range(2, month_diff+10):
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
                    elif j <= 24:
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
            ws.column_dimensions["Y"].width = 13
            for colname in [
                "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", 
                "U", "V", "W", "X", "Z", "AA", "AB", "AC", "AD", "AE", "AF", "AG"
            ]:
                ws.column_dimensions[colname].width = 11
            
        wb.save(output_file)

if __name__ == "__main__":
    main()