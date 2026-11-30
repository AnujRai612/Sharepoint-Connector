import msal
import requests
from urllib.parse import urlparse

def get_access_token(tenant_id, client_id, client_secret):

    app = msal.ConfidentialClientApplication(
        client_id=client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=client_secret
    )

    result = app.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )

    if "access_token" in result:
        return result["access_token"]

    raise Exception(result.get("error_description", "Failed to obtain access token"))

# Testing sharepoint connection --Base sharepoint URL 
def test_sharepoint_connection(access_token, sharepoint_base_url):

    parsed_url = urlparse(sharepoint_base_url)

    if parsed_url.scheme != "https" or not parsed_url.hostname:
        raise ValueError("Invalid SharePoint base URL")

    hostname = parsed_url.hostname

    url = f"https://graph.microsoft.com/v1.0/sites/{hostname}"

    headers = {
        "Authorization": f"Bearer {access_token}"
    }

    response = requests.get(
        url,
        headers=headers,
        timeout=30
    )

    if response.status_code == 200:
        return response.json()

    raise Exception(
        f"SharePoint connection failed: {response.status_code}"
    )