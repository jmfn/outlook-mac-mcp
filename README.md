# Outlook Mac MCP

An MCP (Model Context Protocol) server that lets AI assistants interact with Microsoft Outlook for macOS via AppleScript/JXA.

> **Fork of [syedazharmbnr1/claude-outlook-mcp](https://github.com/syedazharmbnr1/claude-outlook-mcp)** — extended with draft support, HTML email improvements, and additional tooling.

## Features

- **Mail:**
  - Read unread and regular emails
  - Search emails by keywords
  - Send emails with to, cc, and bcc recipients
  - Send HTML-formatted emails
  - Attach files to emails
  - Create draft emails
  - List mail folders
- **Calendar:**
  - View today's events
  - View upcoming events
  - Search for events
  - Create new calendar events
- **Contacts:**
  - List contacts
  - Search contacts by name

## Prerequisites

- macOS with Apple Silicon (M1/M2/M3) or Intel chip
- [Microsoft Outlook for Mac](https://apps.apple.com/us/app/microsoft-outlook/id985367838) installed and configured
- [Bun](https://bun.sh/) installed

## Installation

1. Clone this repository:

```bash
git clone https://github.com/jmfn/outlook-mac-mcp.git
cd outlook-mac-mcp
```

2. Install dependencies:

```bash
bun install
```

3. Update your MCP client configuration (e.g. `claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "outlook-mcp": {
      "command": "/Users/YOURUSERNAME/.bun/bin/bun",
      "args": ["run", "/path/to/outlook-mac-mcp/index.ts"]
    }
  }
}
```

Replace `YOURUSERNAME` with your macOS username and adjust the path accordingly.

4. Restart your MCP client.

5. Grant permissions when prompted:
   - System Preferences > Privacy & Security > Accessibility — grant access to Terminal (or your terminal app)

## Usage

Once installed, you can interact with Outlook through your AI assistant:

- "Check my unread emails in Outlook"
- "Search my emails for 'quarterly report'"
- "Send an email to john@example.com with subject 'Meeting Tomorrow'"
- "What's on my calendar today?"
- "Create a meeting for tomorrow at 2pm"
- "Find contact info for Jane Smith"

## Advanced Features

### HTML Email

```
Send an HTML email to john@example.com with subject "Update" and body "<h1>Hello</h1><p>Here's the latest.</p>"
```

### File Attachments

```
Send an email to jane@example.com with subject "Monthly Report" and attach /Users/me/reports/march.pdf
```

Use absolute file paths for best results.

### Draft Emails

```
Create a draft email to team@example.com with subject "Review this" and body "Please review the attached doc."
```

## Troubleshooting

**Attachment issues:**
- Use absolute file paths
- Confirm the file exists and is readable by the process

**Module not found errors:**
- Run `bun install` to install dependencies
- Or install explicitly: `bun add @modelcontextprotocol/sdk@^1.5.0`

## License

MIT
