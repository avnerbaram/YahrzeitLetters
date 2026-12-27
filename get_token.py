"""Run this ONCE on your own computer. It opens a browser so you can sign in to Google
and approve access, then prints one block of text to save as the GOOGLE_TOKEN_JSON secret."""
import json, sys
from google_auth_oauthlib.flow import InstalledAppFlow

SCOPES = ["https://www.googleapis.com/auth/drive", "https://www.googleapis.com/auth/gmail.send"]
src = sys.argv[1] if len(sys.argv) > 1 else "client_secret.json"
flow = InstalledAppFlow.from_client_secrets_file(src, SCOPES)
creds = flow.run_local_server(port=0, prompt="consent", access_type="offline")
print("\n=== COPY EVERYTHING BETWEEN THE LINES ===")
print(creds.to_json())
print("=== END ===")
