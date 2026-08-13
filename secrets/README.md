Store local credential files in this folder (for example Google service account JSON keys).

This folder is git-ignored by default. Keep only placeholder docs in source control.

Suggested local path example:
- ./secrets/google-service-account.json

Then set:
- GOOGLE_APPLICATION_CREDENTIALS=./secrets/google-service-account.json
