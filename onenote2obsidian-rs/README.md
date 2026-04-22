# OneNote To Obsidian CLI (Rust Edition)

This tool converts your OneNote notebooks to Obsidian-compatible Markdown files using the Microsoft Graph API. It uses the device code flow for secure, browser-based authentication directly from your CLI.

Written in Rust for high performance and zero-dependency distribution. **It is entirely self-sufficient out of the box!**

## Setup Instructions

### 1. Build

Make sure you have Rust and Cargo installed.

```bash
cd onenote2obsidian-rs
cargo build --release
```

The executable will be generated at `target/release/onenote2obsidian-rs`.

### 2. Usage

Run the CLI using the desired Obsidian vault directory. The CLI uses a well-known default Microsoft Client ID, so you don't even need to configure an Azure app!

```bash
./target/release/onenote2obsidian-rs export --output-dir /path/to/your/obsidian/vault
```

The CLI will give you a link and a short code. Open the link in any browser, paste the code, log into your Microsoft Account, and the CLI will take care of the rest!

**(Optional) Custom Client ID:**
If you want to use your own Azure AD App Registration, you can provide it via flag or environment variable:

```bash
export ONENOTE_CLIENT_ID=YOUR_CLIENT_ID
./target/release/onenote2obsidian-rs export --output-dir /path/to/your/obsidian/vault
```

Use the `--help` flag anytime to see available commands:

```bash
./target/release/onenote2obsidian-rs --help
./target/release/onenote2obsidian-rs export --help
./target/release/onenote2obsidian-rs export-local --help
```

### Feature: Local File Export (Experimental)

If you have local `.one` files, you can use the `export-local` command. **Note:** Microsoft's `.one` format is completely proprietary and undocumented. Unlike Python which has some reverse-engineered parsers, the Rust version uses a basic heuristic to extract readable strings and blocks of text directly from the binary. It will not have perfect formatting or extract embedded file attachments.

```bash
./target/release/onenote2obsidian-rs export-local --input-dir /path/to/local/onenote/files --output-dir /path/to/your/obsidian/vault
```
