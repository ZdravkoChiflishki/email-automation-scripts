Search Mail (Outlook) - minimal scaffold

This repository contains a minimal Python CLI to search an Outlook mailbox via Microsoft Graph and pretty-print matches.

Quick start

1. Create an Azure AD app registration and set `Redirect URI` type to `Public client/native` or allow device code flow. Note the `Application (client) ID`.
2. Copy the client id into an environment variable `AZURE_CLIENT_ID`.
3. Install requirements:

```bash
python -m pip install -r requirements.txt
```

4. Run the CLI:

```bash
export AZURE_CLIENT_ID=your-client-id
python search_mail.py "invoice 2025" --limit 5
```

Notes
- This is a minimal scaffold: `search_mail.py` demonstrates device-code auth and a simple Graph search. Depending on tenant settings, `$search` might not be allowed; the script falls back to a naive `$filter`.
- For production use: add robust paging, attachment downloading, token caching, better folder resolution and tests.
# email-automation-scripts
