import requests
import json
import pandas as pd

# === Paramètres OAuth2 ===
CLIENT_ID = "1000.4ZFCIPZ3F9YJULTF1V1XTC4JMD58JS"
CLIENT_SECRET = "11e406518a0ab3a8708591e10f5d15e9b0491fbe98"
REFRESH_TOKEN = "1000.9337a4a8c1930b3c66ac358b3eb77cd9.ef020ec5e86830e1b6c9905d059d914b"

def get_access_token():
    """Récupère un access_token à partir du refresh_token."""
    token_url = "https://accounts.zoho.com/oauth/v2/token"
    payload = {
        "refresh_token": REFRESH_TOKEN,
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "grant_type": "refresh_token"
    }
    response = requests.post(token_url, data=payload)
    response.raise_for_status()
    return response.json()["access_token"]

def send_json_file_to_zoho_sheet(resource_id, worksheet_name, json_file_path):
    # Charger le JSON (colonnes)
    with open(json_file_path, "r", encoding="utf-8") as f:
        column_json = json.load(f)

    # Convertir en lignes
    df = pd.DataFrame(column_json)
    data_array = df.to_dict(orient="records")
    json_data = json.dumps(data_array)

    # Préparer la requête
    url = f"https://sheet.zoho.com/api/v2/{resource_id}"
    params = {
        "method": "worksheet.records.add",
        "worksheet_name": worksheet_name,
        "header_row": 1,
        "json_data": json_data
    }

    headers = {
        "Content-Type": "application/x-www-form-urlencoded",
        "Authorization": f"Zoho-oauthtoken {get_access_token()}"
    }

    # Envoyer
    response = requests.post(url, headers=headers, data=params)
    print("📤 Statut :", response.status_code)
    print("📦 Réponse :", response.text)

# === Appel du script ===
send_json_file_to_zoho_sheet(
    resource_id="6y79kafa9dd6983f64ce49c87122f9fb6f496",  # Doit venir d'une feuille créée par l'API
    worksheet_name="Sheet5",
    json_file_path="rapport_analyse.json"
)
