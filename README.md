# OneNote To Obsidian CLI

This tool converts your OneNote notebooks to Obsidian-compatible Markdown files using the Microsoft Graph API. It uses the device code flow for secure, browser-based authentication directly from your CLI.

## Prerequisites

1.  **Python 3.8+**
2.  **Microsoft Entra ID (Azure AD) App Registration**: You need a Client ID to access the Microsoft Graph API.

## Setup Instructions

### 1. Create a Microsoft Entra ID App

To use the Microsoft Graph API, you must register an application in the Azure Portal:

1. Go to the [Azure Portal - App Registrations](https://portal.azure.com/#blade/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) and sign in with your Microsoft account.
2. Click **New registration**.
3. Name your app (e.g., `OneNote-To-Obsidian-CLI`).
4. Under **Supported account types**, select **Accounts in any organizational directory (Any Microsoft Entra ID tenant - Multitenant) and personal Microsoft accounts (e.g. Skype, Xbox)**.
5. Click **Register**.
6. On the app overview page, copy the **Application (client) ID**. You will need this for the CLI.
7. Go to **Authentication** (on the left menu).
8. Under **Advanced settings**, set **Allow public client flows** to **Yes**. Click **Save**.
9. Go to **API permissions**. Click **Add a permission** -> **Microsoft Graph** -> **Delegated permissions**.
10. Search for and check `Notes.Read`. Click **Add permissions**.

### 2. Install Dependencies

You can run this project inside a Python virtual environment:

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

*(Note: If you haven't created a requirements.txt, just install the packages: `pip install msal requests markdownify click beautifulsoup4 pyOneNote`)*

### 3. Usage

#### Option A: Cloud Export via Microsoft Graph API (Recommended)

Run the CLI using your Client ID and the desired Obsidian vault directory:

```bash
python onenote2obsidian.py export --client-id YOUR_CLIENT_ID --output-dir /path/to/your/obsidian/vault
```

**Alternative:** Set the `ONENOTE_CLIENT_ID` environment variable to avoid passing it every time.

```bash
export ONENOTE_CLIENT_ID=YOUR_CLIENT_ID
python onenote2obsidian.py export --output-dir /path/to/your/obsidian/vault
```

The CLI will output a device code and a URL (`https://microsoft.com/devicelogin`). Open the URL in your browser, enter the code, and sign in. The CLI will then automatically start downloading and converting your notebooks.

#### Option B: Local `.one` File Export (Experimental)

If you have local `.one` files, you can use the `export-local` command. **Note:** Microsoft's `.one` format is proprietary and heavily binary. The CLI uses `pyOneNote` to heuristically extract whatever raw text and embedded files (like images or attachments) it can find. The formatting will not be perfect.

```bash
python onenote2obsidian.py export-local --input-dir /path/to/local/onenote/files --output-dir /path/to/your/obsidian/vault
```

This will scan the input directory recursively, extract raw text into Markdown files, and place any embedded files into an attachments folder next to the generated Markdown file.
