import os
import sys
import json
import requests
import click
import msal
from bs4 import BeautifulSoup
from markdownify import markdownify as md

# Imports for local OneNote parsing
try:
    from pyOneNote.OneDocument import OneDocment
    from pyOneNote.Header import Header
except ImportError:
    OneDocment = None


# Microsoft Graph API endpoints
GRAPH_API_ENDPOINT = 'https://graph.microsoft.com/v1.0'
AUTHORITY = 'https://login.microsoftonline.com/common'
SCOPES = ['Notes.Read']

TOKEN_CACHE_FILE = 'token_cache.bin'

def _load_cache():
    cache = msal.SerializableTokenCache()
    if os.path.exists(TOKEN_CACHE_FILE):
        cache.deserialize(open(TOKEN_CACHE_FILE, "r").read())
    return cache

def _save_cache(cache):
    if cache.has_state_changed:
        with open(TOKEN_CACHE_FILE, "w") as f:
            f.write(cache.serialize())

def get_access_token(client_id):
    cache = _load_cache()
    app = msal.PublicClientApplication(
        client_id, authority=AUTHORITY, token_cache=cache
    )

    result = None
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise ValueError("Failed to create device flow")

        click.echo(flow["message"])
        sys.stdout.flush()

        result = app.acquire_token_by_device_flow(flow)

    _save_cache(cache)

    if "access_token" in result:
        return result["access_token"]
    else:
        click.echo(result.get("error"))
        click.echo(result.get("error_description"))
        raise Exception("Failed to get access token")

def make_graph_call(token, endpoint):
    headers = {'Authorization': f'Bearer {token}'}
    items = []
    url = endpoint
    while url:
        response = requests.get(url, headers=headers)
        response.raise_for_status()
        data = response.json()
        items.extend(data.get('value', []))
        url = data.get('@odata.nextLink')
    return {'value': items}

def make_graph_call_raw(token, endpoint):
    headers = {'Authorization': f'Bearer {token}'}
    response = requests.get(endpoint, headers=headers)
    response.raise_for_status()
    return response.text

def sanitize_filename(name):
    keepcharacters = (' ', '.', '_', '-')
    return "".join(c for c in name if c.isalnum() or c in keepcharacters).rstrip()

def extract_images(soup, token, output_dir):
    # This is a placeholder for image extraction, as OneNote returns images as URLs that need auth to download
    # For now, we will leave the src as is, but Obsidian might not load them if they require auth
    # A complete solution would download them to an 'attachments' folder.
    pass

@click.group()
def cli():
    """CLI to convert OneNote notebooks to Obsidian compatible MD files."""
    pass

@cli.command()
@click.option('--client-id', required=True, help='Azure AD App Client ID', envvar='ONENOTE_CLIENT_ID')
@click.option('--output-dir', required=True, type=click.Path(), help='Path to your Obsidian vault')
def export(client_id, output_dir):
    """Export all OneNote notebooks to Obsidian Markdown files."""
    click.echo("Authenticating...")
    try:
        token = get_access_token(client_id)
    except Exception as e:
        click.echo(f"Authentication failed: {e}")
        sys.exit(1)

    click.echo("Successfully authenticated. Fetching notebooks...")
    
    os.makedirs(output_dir, exist_ok=True)

    try:
        notebooks_data = make_graph_call(token, f"{GRAPH_API_ENDPOINT}/me/onenote/notebooks")
        notebooks = notebooks_data.get('value', [])
        
        for notebook in notebooks:
            notebook_name = sanitize_filename(notebook['displayName'])
            notebook_path = os.path.join(output_dir, notebook_name)
            os.makedirs(notebook_path, exist_ok=True)
            click.echo(f"Processing Notebook: {notebook_name}")
            
            sections_url = notebook.get('sectionsUrl')
            if not sections_url:
                continue
                
            sections_data = make_graph_call(token, sections_url)
            sections = sections_data.get('value', [])
            
            for section in sections:
                section_name = sanitize_filename(section['displayName'])
                section_path = os.path.join(notebook_path, section_name)
                os.makedirs(section_path, exist_ok=True)
                click.echo(f"  Processing Section: {section_name}")
                
                pages_url = section.get('pagesUrl')
                if not pages_url:
                    continue
                    
                pages_data = make_graph_call(token, pages_url)
                pages = pages_data.get('value', [])
                
                for page in pages:
                    page_name = sanitize_filename(page['title'])
                    if not page_name:
                        page_name = "Untitled Page"
                    click.echo(f"    Exporting Page: {page_name}")
                    
                    content_url = page.get('contentUrl')
                    if not content_url:
                        continue
                        
                    html_content = make_graph_call_raw(token, f"{content_url}?includeIDs=true")
                    
                    # Convert to Markdown
                    soup = BeautifulSoup(html_content, 'html.parser')
                    
                    # Optional: extract images here
                    
                    md_content = md(str(soup), heading_style="ATX")
                    
                    # Write to file
                    file_path = os.path.join(section_path, f"{page_name}.md")
                    with open(file_path, "w", encoding="utf-8") as f:
                        f.write(md_content)

        click.echo("Export completed successfully!")

    except requests.exceptions.HTTPError as e:
        click.echo(f"API Error: {e}")
        sys.exit(1)

def extract_text_from_properties(properties):
    # Extremely basic heuristic to find text content in proprietary ObjectSpace properties.
    # We look for strings and concatenate them. Since .one files are binary objects,
    # pyOneNote yields nested dicts. We extract anything that looks like text.
    lines = []
    for prop_set in properties:
        val = prop_set.get('val', {})
        for k, v in val.items():
            if isinstance(v, str) and len(v) > 0 and v.isprintable():
                # Avoid binary hashes and GUID-like strings if they are too random,
                # but for simplicity we'll just include printable strings.
                if len(v) > 5 or ' ' in v:
                    lines.append(v)
    return lines

@cli.command()
@click.option('--input-dir', required=True, type=click.Path(exists=True), help='Path containing local .one files')
@click.option('--output-dir', required=True, type=click.Path(), help='Path to your Obsidian vault')
def export_local(input_dir, output_dir):
    """(Experimental) Export local .one files to Obsidian Markdown files."""
    if OneDocment is None:
        click.echo("pyOneNote is not installed. Run: pip install pyOneNote")
        sys.exit(1)
        
    os.makedirs(output_dir, exist_ok=True)
    click.echo(f"Scanning '{input_dir}' for .one files...")
    
    for root, dirs, files in os.walk(input_dir):
        for file in files:
            if file.lower().endswith('.one'):
                file_path = os.path.join(root, file)
                rel_path = os.path.relpath(file_path, input_dir)
                
                # Create corresponding output directory
                out_path = os.path.join(output_dir, os.path.dirname(rel_path))
                os.makedirs(out_path, exist_ok=True)
                
                page_name = sanitize_filename(os.path.splitext(file)[0])
                md_file_path = os.path.join(out_path, f"{page_name}.md")
                attachments_dir = os.path.join(out_path, f"{page_name}_attachments")
                
                click.echo(f"  Processing Local File: {rel_path}")
                try:
                    with open(file_path, "rb") as f:
                        doc = OneDocment(f)
                        data = doc.get_json()
                        raw_files = doc.get_files() # Get raw content directly, bypass get_json hex
                        
                        # Extract strings
                        text_lines = extract_text_from_properties(data.get('properties', []))
                        
                        md_lines = [f"# {page_name}\n\n*Note: Exported from local .one file via heuristic parsing.*\n"]
                        md_lines.extend(text_lines)
                        
                        # Extract embedded files
                        if raw_files:
                            os.makedirs(attachments_dir, exist_ok=True)
                            md_lines.append("\n\n## Embedded Files\n")
                            for guid, f_info in raw_files.items():
                                ext = f_info.get("extension", "")
                                if ext and not ext.startswith("."):
                                    ext = "." + ext
                                
                                att_name = f"{guid}{ext}"
                                att_path = os.path.join(attachments_dir, att_name)
                                
                                # Write file
                                with open(att_path, "wb") as out_f:
                                    out_f.write(f_info.get("content", b""))
                                
                                md_lines.append(f"![[{page_name}_attachments/{att_name}]]\n")

                        with open(md_file_path, "w", encoding="utf-8") as out_md:
                            out_md.write("\n\n".join(md_lines))
                except Exception as e:
                    click.echo(f"    Failed to process {file}: {e}")
                    
    click.echo("Local export completed!")

if __name__ == '__main__':
    cli()
