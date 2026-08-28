Store local credential files in this folder (for example Google service account JSON keys).

This folder is git-ignored by default. Keep only placeholder docs in source control.

Suggested local path example:
- ./secrets/google-service-account.json

Then set:
- GOOGLE_APPLICATION_CREDENTIALS=./secrets/google-service-account.json

Microsoft Graph POC notes:
- Store the token cache here as ./secrets/microsoft-graph-token.json
- Configure your app with MICROSOFT_GRAPH_CLIENT_ID, MICROSOFT_GRAPH_LIST_SITE_ID, and MICROSOFT_GRAPH_LIST_ID
- Open /microsoft in the app to connect a Microsoft 365 business account with device-code sign in
