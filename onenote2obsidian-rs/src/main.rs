use clap::{Parser, Subcommand};
use html2md::parse_html;
use reqwest::{Client, ClientBuilder};
use serde::{Deserialize, Serialize};
use std::env;
use std::fs::{self, File};
use std::io::{self, Read, Write};
use std::path::{Path, PathBuf};
use std::time::Duration;
use walkdir::WalkDir;

// Authentication Constants
const AUTHORITY: &str = "https://login.microsoftonline.com/common";
const SCOPES: &str = "Notes.Read";
const GRAPH_API_ENDPOINT: &str = "https://graph.microsoft.com/v1.0";

#[derive(Parser, Debug)]
#[command(
    name = "onenote2obsidian",
    about = "CLI to convert OneNote notebooks to Obsidian compatible MD files.",
    version = "1.0",
    author = "Opencode"
)]
struct Cli {
    #[command(subcommand)]
    command: Commands,
}

#[derive(Subcommand, Debug)]
enum Commands {
    /// Export all OneNote notebooks to Obsidian Markdown files
    Export {
        /// Azure AD App Client ID (defaults to Microsoft Office Client ID)
        #[arg(long, env = "ONENOTE_CLIENT_ID", default_value = "d3590ed6-52b3-4102-aeff-aad2292ab01c")]
        client_id: String,

        /// Path to your Obsidian vault
        #[arg(long, required = true)]
        output_dir: PathBuf,
    },
    /// (Experimental) Export local .one files to Obsidian Markdown files.
    ExportLocal {
        /// Path containing local .one files
        #[arg(long, required = true)]
        input_dir: PathBuf,

        /// Path to your Obsidian vault
        #[arg(long, required = true)]
        output_dir: PathBuf,
    },
}

#[derive(Deserialize, Debug)]
struct DeviceCodeResponse {
    user_code: String,
    device_code: String,
    verification_uri: String,
    expires_in: u64,
    interval: u64,
    message: String,
}

#[derive(Deserialize, Debug)]
struct TokenResponse {
    access_token: Option<String>,
    error: Option<String>,
}

#[derive(Deserialize, Debug)]
struct GraphResponse {
    value: Vec<serde_json::Value>,
    #[serde(rename = "@odata.nextLink")]
    next_link: Option<String>,
}

#[tokio::main]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let cli = Cli::parse();

    match &cli.command {
        Commands::Export { client_id, output_dir } => {
            println!("Authenticating via Device Code Flow...");
            let token = authenticate(client_id).await?;
            println!("Authentication successful! Fetching notebooks...");

            fs::create_dir_all(output_dir)?;
            let client = Client::new();

            let notebooks_url = format!("{}/me/onenote/notebooks", GRAPH_API_ENDPOINT);
            let notebooks = fetch_graph_items(&client, &token, &notebooks_url).await?;

            for notebook in notebooks {
                let notebook_name = sanitize_filename(notebook["displayName"].as_str().unwrap_or("Untitled"));
                let notebook_path = output_dir.join(&notebook_name);
                fs::create_dir_all(&notebook_path)?;
                println!("Processing Notebook: {}", notebook_name);

                if let Some(sections_url) = notebook["sectionsUrl"].as_str() {
                    let sections = fetch_graph_items(&client, &token, sections_url).await?;
                    for section in sections {
                        let section_name = sanitize_filename(section["displayName"].as_str().unwrap_or("Untitled"));
                        let section_path = notebook_path.join(&section_name);
                        fs::create_dir_all(&section_path)?;
                        println!("  Processing Section: {}", section_name);

                        if let Some(pages_url) = section["pagesUrl"].as_str() {
                            let pages = fetch_graph_items(&client, &token, pages_url).await?;
                            for page in pages {
                                let page_name = sanitize_filename(page["title"].as_str().unwrap_or("Untitled Page"));
                                println!("    Exporting Page: {}", page_name);

                                if let Some(content_url) = page["contentUrl"].as_str() {
                                    let content_endpoint = format!("{}?includeIDs=true", content_url);
                                    let html_content = client
                                        .get(&content_endpoint)
                                        .header("Authorization", format!("Bearer {}", token))
                                        .send()
                                        .await?
                                        .text()
                                        .await?;

                                    // Convert to Markdown
                                    let md_content = parse_html(&html_content);
                                    let file_path = section_path.join(format!("{}.md", page_name));
                                    fs::write(file_path, md_content)?;
                                }
                            }
                        }
                    }
                }
            }
            println!("Export completed successfully!");
        }
        Commands::ExportLocal { input_dir, output_dir } => {
            println!("(Experimental) Scanning '{}' for .one files...", input_dir.display());
            fs::create_dir_all(output_dir)?;

            for entry in WalkDir::new(input_dir).into_iter().filter_map(|e| e.ok()) {
                if entry.path().is_file() && entry.path().extension().and_then(|s| s.to_str()) == Some("one") {
                    let file_path = entry.path();
                    let rel_path = file_path.strip_prefix(input_dir).unwrap_or(file_path);
                    let out_path = output_dir.join(rel_path.parent().unwrap_or(Path::new("")));
                    fs::create_dir_all(&out_path)?;

                    let page_name = sanitize_filename(file_path.file_stem().unwrap().to_str().unwrap_or("Untitled"));
                    let md_file_path = out_path.join(format!("{}.md", page_name));

                    println!("  Processing Local File: {}", rel_path.display());

                    // Read local binary file and extract printable strings
                    let mut file = File::open(file_path)?;
                    let mut buffer = Vec::new();
                    file.read_to_end(&mut buffer)?;

                    // A very basic text extraction for binary files in Rust without a pyOneNote equivalent
                    let extracted_text = extract_strings(&buffer);

                    let mut md_content = format!("# {}\n\n*Note: Exported from local .one file via basic Rust string extraction.*\n\n", page_name);
                    for line in extracted_text {
                        md_content.push_str(&line);
                        md_content.push('\n');
                    }

                    fs::write(md_file_path, md_content)?;
                }
            }
            println!("Local export completed!");
        }
    }

    Ok(())
}

async fn authenticate(client_id: &str) -> Result<String, Box<dyn std::error::Error>> {
    let client = Client::new();

    // 1. Device Code Request
    let device_code_url = format!("{}/oauth2/v2.0/devicecode", AUTHORITY);
    let params = [
        ("client_id", client_id),
        ("scope", SCOPES),
    ];
    let res = client.post(&device_code_url).form(&params).send().await?;
    let device_resp: DeviceCodeResponse = res.json().await?;

    println!("{}", device_resp.message);

    // 2. Poll for Token
    let token_url = format!("{}/oauth2/v2.0/token", AUTHORITY);
    let token_params = [
        ("tenant", "common"),
        ("client_id", client_id),
        ("grant_type", "urn:ietf:params:oauth:grant-type:device_code"),
        ("device_code", &device_resp.device_code),
    ];

    loop {
        tokio::time::sleep(Duration::from_secs(device_resp.interval)).await;
        
        let res = client.post(&token_url).form(&token_params).send().await?;
        let token_resp: TokenResponse = res.json().await?;

        if let Some(token) = token_resp.access_token {
            return Ok(token);
        } else if let Some(error) = token_resp.error {
            if error != "authorization_pending" {
                return Err(Box::from(format!("Authentication error: {}", error)));
            }
        }
    }
}

async fn fetch_graph_items(client: &Client, token: &str, endpoint: &str) -> Result<Vec<serde_json::Value>, Box<dyn std::error::Error>> {
    let mut items = Vec::new();
    let mut current_url = endpoint.to_string();

    loop {
        let res = client
            .get(&current_url)
            .header("Authorization", format!("Bearer {}", token))
            .send()
            .await?;
        
        if !res.status().is_success() {
            return Err(Box::from(format!("API Error: {}", res.status())));
        }

        let data: GraphResponse = res.json().await?;
        items.extend(data.value);

        match data.next_link {
            Some(link) => current_url = link,
            None => break,
        }
    }

    Ok(items)
}

fn sanitize_filename(name: &str) -> String {
    name.chars()
        .filter(|c| c.is_alphanumeric() || *c == ' ' || *c == '.' || *c == '_' || *c == '-')
        .collect::<String>()
        .trim_end()
        .to_string()
}

// Basic string extraction heuristic for binary files
fn extract_strings(data: &[u8]) -> Vec<String> {
    let mut strings = Vec::new();
    let mut current_str = String::new();

    for &b in data {
        if (b >= 32 && b <= 126) || b == b'\n' || b == b'\t' {
            current_str.push(b as char);
        } else {
            if current_str.len() > 5 && current_str.contains(' ') {
                strings.push(current_str.clone());
            }
            current_str.clear();
        }
    }

    if current_str.len() > 5 && current_str.contains(' ') {
        strings.push(current_str);
    }

    strings
}
