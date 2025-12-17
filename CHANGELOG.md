# Changelog

All notable changes to the Microsoft Graph MCP Server.

## [1.0.0] - 2025-12-16

### Added
- Initial release of Microsoft Graph MCP Server
- **Authentication**: MSAL client credentials flow with automatic token refresh
- **SharePoint**: Site search, file browsing, content retrieval
- **OneDrive**: User file listing and search
- **Outlook**: Email search, recent emails, full message retrieval
- **Teams**: Team listing, channel browsing, message retrieval
- **Calendar**: Event listing, search, details
- **Users**: Directory listing and user details
- Code execution sandbox with restricted imports
- MCP server with single `execute_code` tool
- Comprehensive README and documentation
- Context folder for project tracking

### Security
- Read-only permissions only (no write access)
- Sandboxed Python execution
- Environment variable credential storage
- Token never exposed to Claude

### Technical
- Python 3.x compatible
- Dependencies: msal, requests, mcp, python-dotenv
- ~950 lines of code across 4 modules
