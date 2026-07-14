# Microsoft Graph MCP Server

Read-only access to Microsoft 365 suite via Model Context Protocol.

## Architecture

![Architecture Diagram](diagrams/2025-12-17_1515_msgraph-mcp-architecture.svg)

The diagram shows the complete system architecture including Claude Code integration, MCP server components, Azure AD authentication, Microsoft Graph API gateway, and M365 services (SharePoint, OneDrive, Outlook, Teams, Calendar).

## Features

- **SharePoint**: Search sites, list files, get content
- **OneDrive**: Browse user files, search
- **Outlook**: Search emails, read messages
- **Teams**: List teams/channels, read messages
- **Calendar**: View events, search calendar

## Setup

**📖 For detailed setup instructions, see [SETUP.md](SETUP.md)**

### Quick Start

1. **Azure AD App Registration**: Register app with Application permissions
2. **Install**: `pip install -r requirements.txt`
3. **Configure**: Add credentials to `~/.claude.json`
4. **Test**: `msgraph.test_connection()`

### Required Azure AD Permissions

Register an Azure AD app with these **Application** permissions:
- `Sites.Read.All` - SharePoint
- `Files.Read.All` - OneDrive/SharePoint files
- `Mail.Read` - Outlook
- `ChannelMessage.Read.All` - Teams messages
- `Chat.Read.All` - Teams chats
- `Calendars.Read` - Calendar
- `User.Read.All` - User directory
- `Group.Read.All` - Teams/Groups

Grant admin consent for all permissions.

### 2. Install Dependencies

```bash
cd ~/.claude/mcp-servers/msgraph-mcp
pip install -r requirements.txt
```

### 3. Configure Claude

Add to `~/.claude.json`:

```json
{
  "mcpServers": {
    "msgraph-mcp": {
      "type": "stdio",
      "command": "python3",
      "args": ["/Users/thianseongyee/.claude/mcp-servers/msgraph-mcp/server.py"],
      "env": {
        "AZURE_CLIENT_ID": "your-client-id",
        "AZURE_TENANT_ID": "your-tenant-id",
        "AZURE_CLIENT_SECRET": "your-client-secret"
      }
    }
  }
}
```

## Usage

Access via `msgraph` module in code execution:

```python
# Test connection
result = msgraph.test_connection()

# Search SharePoint files
result = msgraph.search_files("formulation xlsx", limit=10)

# List recent emails
result = msgraph.list_recent_emails("user@company.com", limit=20)

# Get Teams channels
teams = msgraph.list_teams()
channels = msgraph.list_channels(teams['items'][0]['id'])

# View calendar
result = msgraph.list_events("user@company.com", days_ahead=7)
```

## Available Functions

### Connection
- `test_connection()` - Test API connectivity
- `list_users(query, limit)` - Search users
- `get_user(email)` - User details

### SharePoint
- `search_sites(query, limit)` - Find sites
- `list_site_contents(site_id, path)` - Browse folders
- `search_files(query, site_id, limit)` - Search files
- `get_file_content(site_id, item_id)` - Read file
- `get_file_metadata(site_id, item_id)` - File info

### OneDrive
- `list_user_files(email, path)` - Browse OneDrive
- `search_user_files(email, query, limit)` - Search files

### Outlook
- `search_emails(query, email, limit)` - Search mail
- `list_recent_emails(email, limit, folder)` - Recent mail
- `get_email(email, message_id)` - Full email

### Teams
- `list_teams(limit)` - List teams
- `list_channels(team_id)` - Team channels
- `get_channel_messages(team_id, channel_id, limit)` - Messages
- `search_channel_messages(team_id, channel_id, query)` - Search

### Calendar
- `list_events(email, days_ahead)` - Upcoming events
- `search_events(email, query, limit)` - Search calendar
- `get_event(email, event_id)` - Event details

## Security

- **Read-only**: `GraphClient` only issues `GET` requests (plus one `POST` to the
  read-only Microsoft Search API). Non-read-only requests are rejected in code,
  not just by convention. Actual write access still also depends on the Azure AD
  app registration only being granted the `*.Read*` permissions listed above.
- **Isolated code execution**: `execute_code` runs untrusted code in a separate
  subprocess (`src/sandbox_worker.py`), compiled with
  [RestrictedPython](https://restrictedpython.readthedocs.io/) rather than a
  hand-restricted `exec()`. That subprocess is started with a minimal
  environment and never imports `requests`, `msal`, or the Graph client - it
  has no credentials and no path to acquire any. The only way it can touch
  Microsoft Graph is by sending an RPC request back to the parent process for
  one of a fixed set of allowed `msgraph.*` calls, which the parent validates
  against an allowlist before executing.
- **Enforced timeout**: the parent process kills the worker subprocess if it
  doesn't finish within the requested `timeout`.
- **App-only auth**: No user credentials stored
- **Token managed**: Automatic refresh; the access token lives only in the
  trusted parent process and is never available to executed code

### Residual risk

Code the LLM writes still runs as a real OS process with the same
file-system and network permissions as whatever account runs the MCP server
- it simply has no Graph credentials, since those never leave the parent
process. This is the same risk profile as any "let an LLM run code" tool.
Full OS-level containment (containers, network namespaces) is not
implemented here.
