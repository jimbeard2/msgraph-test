import msal
import requests

CLIENT_ID =  "xxxxxxxxxxxx"   # The ID from Azure App Registration
TENANT_ID = "consumers"     # this is the magic value for personal accounts

def get_access_token():
    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority="https://login.microsoftonline.com/consumers"
    )

    scopes = ["Files.ReadWrite", "offline_access"]

    flow = app.initiate_device_flow(scopes=scopes)
    if "user_code" not in flow:
        raise Exception("Failed to create device flow")

    print("Go to:", flow["verification_uri"])
    print("Enter code:", flow["user_code"])

    result = app.acquire_token_by_device_flow(flow)
    return result["access_token"]

# Example: list files in OneDrive
def list_onedrive_files(token):
    url = "https://graph.microsoft.com/v1.0/me/drive/root/children"
    headers = {"Authorization": f"Bearer {token}"}
    r = requests.get(url, headers=headers)
    print(r.json())

def main():
    token = get_access_token()
    list_onedrive_files(token)

if __name__ == "__main__":
    main()

