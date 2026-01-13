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

access_token = get_access_token()
headers = {
    "Authorization": f"Bearer {access_token}",
    "OData-MaxVersion": "4.0",
    "OData-Version": "4.0",
    "Accept": "application/json"
}

sales_plan = get_table_data(headers, "cr818_sales_plan_objectives")

print(f"テーブル行数: {len(sales_plan)}")

for idx, row in sales_plan.iterrows():
    record_id = row["cr818_sales_plan_objectiveid"]
    url = f"{BASE_URL}/cr818_sales_plan_objectives({record_id})"
    
    response = requests.delete(url, headers=headers)

    if response.status_code in (200, 204):
        print(f"削除成功: {record_id}")
    else:
        print(f"削除失敗: {record_id}, {response.status_code}, {response.text}")