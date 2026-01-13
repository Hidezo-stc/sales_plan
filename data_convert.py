import pandas as pd
import datetime
import os
import dotenv
import requests
from msal import ConfidentialClientApplication

dotenv.load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
RESOURCE = os.getenv("RESOURCE")
BASE_URL = f"{RESOURCE}/api/data/v9.2"

def convert_col(col):
    if isinstance(col, (pd.Timestamp, datetime.datetime)):
        return col.strftime("%Y-%m")
    return col

def convert_data(file_path, st):

    filename = os.path.basename(file_path)
    sales_name = filename.split("_")[1]
    print(f"Sales Name: {sales_name}")
    
    start_date = (pd.to_datetime(st) + pd.DateOffset(months=1))
    start = (pd.to_datetime(st) + pd.DateOffset(months=1)).strftime("%Y-%m")
    end = (pd.to_datetime(st) + pd.DateOffset(months=4)).strftime("%Y-%m")

    # --- Excel読み込み ---
    df = pd.read_excel(
        file_path,
        sheet_name="計画・目標入力用",
        skiprows=10,
    )
    df = df.iloc[:, 1:]
    df = df.fillna(method="ffill")
    df = df[
        (df["分類"] == "計画/目標") &
        (df["クライアント"] != "合計")
    ]

    # --- 列名の日付を YYYY-MM に統一 ---
    df.columns = [convert_col(col) for col in df.columns]

    # --- 4ヶ月分の target_month を作成 ---
    # start = pd.to_datetime(st)
    target_months = [(start_date + pd.DateOffset(months=i)).strftime("%Y-%m") for i in range(4)]

    fixed_cols = ["クライアント", "KGI"]
    df = df[fixed_cols + target_months]

    # --- melt ---
    df_long = df.melt(
        id_vars=fixed_cols,
        value_vars=target_months,
        var_name="target_month",
        value_name="value",
    )

    # --- pivot（売上・人月だけ横持ち） ---
    df_pivot = df_long.pivot_table(
        index=["クライアント", "target_month"],
        columns="KGI",
        values="value",
        aggfunc="first",
    ).reset_index()

    df_pivot.columns.name = None

    # --- 営業担当 ---
    df_pivot["sales_name"] = sales_name

    # --- フラグ ---
    df_pivot["submit_month_flag"] = df_pivot["target_month"].apply(
        lambda x: True if x == start else False
    )
    df_pivot["target_month_flag"] = df_pivot["target_month"].apply(
        lambda x: True if x == end else False
    )
    
    df_pivot["submit_date"] = st
    
    return df_pivot

# アクセストークン取得関数
def get_access_token():
    auth_app = ConfidentialClientApplication(
        client_id=CLIENT_ID,
        client_credential=CLIENT_SECRET,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}"
    )
    scopes = [f"{RESOURCE}/.default"]
    token_result = auth_app.acquire_token_for_client(scopes=scopes)
    if "access_token" not in token_result:
        raise Exception(f"アクセストークンの取得に失敗しました: {token_result.get('error_description')}")
    access_token = token_result["access_token"]
        
    return access_token

def get_table_data(headers, table_name):
    # Dataverse API で会社テーブルを取得する処理を書く
    table = []
    url = f"{BASE_URL}/{table_name}"
    while url:
        response = requests.get(url, headers=headers)
        response.raise_for_status()
        data = response.json()
        table.extend(data.get("value", []))
        url = data.get("@odata.nextLink", None)
        
    return pd.DataFrame(table)

def create_record(idx, table_name, headers, data):
    # Dataverse API でレコード作成する処理を書く
    response = requests.post(
        f"{BASE_URL}/{table_name}",
        json=data,
        headers=headers
    )
    if response.status_code in [201, 204]:  # 201 (データ作成), 204 (成功)
        print(f"✅ {idx+1}: レコードの登録に成功")
    else:
        print(f"❌ {idx+1}: レコードの登録に失敗: {response.status_code}")
        print(response.json())

def main():
    month_folders = [
        # "2025-03", 
        # "2025-04", 
        # "2025-05", 
        # "2025-06", 
        # "2025-07", 
        # "2025-08", 
        # "2025-09", 
        # "2025-10", 
        # "2025-11", 
        "2025-12",
    ]
    root_folder = r"C:\Sales_plan"
    all_data = pd.DataFrame()
    
    for month_folder in month_folders:
        folder_path = os.path.join(root_folder, month_folder)
        
        st = month_folder
        file_names = [f for f in os.listdir(folder_path) if f.endswith(".xlsx")]
        
        for file_name in file_names:
            file_path = os.path.join(folder_path, file_name)
            data = convert_data(file_path, st)

            all_data = pd.concat([all_data, data], ignore_index=True)        
        
    # Dataverse 側の会社テーブルを取得
    access_token = get_access_token()
    headers = {
        "Authorization": f"Bearer {access_token}",
        "OData-MaxVersion": "4.0",
        "OData-Version": "4.0",
        "Accept": "application/json"
    }
    
    companies = get_table_data(headers, "cr818_companies")
    talents = get_table_data(headers, "cr818_talents")

    # 例：Dataverse 側の会社名列が "company_name" なら
    rows = pd.merge(all_data, companies[["cr818_companyid", "cr818_txt_company_name_short"]], left_on="クライアント", right_on="cr818_txt_company_name_short", how='left')
    rows = pd.merge(rows, talents[["cr818_talentid", "cr818_name_japanese"]], left_on="sales_name", right_on="cr818_name_japanese", how='left')
    rows = rows.fillna({"cr818_companyid": "9d8ea44d-b5d1-f011-8544-0022486270ef", "売上": 0, "人月": 0})

    print(f"登録予定データ行数: {len(rows)}")

    for idx, row in rows.iterrows():

        create_data = {
            "cr818_txt_submission_date": f"{row['submit_date']}",
            "cr818_ref_sales@odata.bind": f"/cr818_talents({row['cr818_talentid']})",
            "cr818_ref_company_name@odata.bind": f"/cr818_companies({row['cr818_companyid']})",
            "cr818_txt_target_date": row["target_month"],
            "cr818_num_amount": int(row.get("売上", 0)),
            "cr818_num_assign_rate": int(row.get("人月", 0)),
            "cr818_sel_submission": row["submit_month_flag"],
            "cr818_sel_target": row["target_month_flag"],
        }

        create_record(idx, "cr818_sales_plan_objectives", headers, create_data)

    print("データ登録が完了しました。")

if __name__ == "__main__":
    main()
