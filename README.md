# teams-status

A CLI tool to fetch Microsoft Teams presence information using the Microsoft Graph API.

## Setup

### 1. Install dependencies

```bash
uv sync
```

### 2. Configure environment variables

Copy the example environment file and fill in your Azure OAuth credentials:

```bash
cp .envrc.example .envrc
# Edit .envrc with your TENANT_ID and CLIENT_ID
```

If you're using [direnv](https://direnv.net/), allow the `.envrc` file:

```bash
direnv allow
```

Otherwise, source it manually before running:

```bash
source .envrc
```

### 3. Run the tool

```bash
uv run teams-status
```

On first run, it will open a browser for authentication. Subsequent runs will use the cached refresh token.

## Configuration

Environment variables (set in `.envrc`):

- `TENANT_ID` - Your Azure AD tenant ID
- `CLIENT_ID` - Your Azure OAuth application client ID
- `PORT` - Local server port for OAuth callback (default: 5013)

## Token Management

- Access tokens expire in ~1 hour but are automatically refreshed
- Refresh tokens are long-lived (~180 days) and cached in `.token-cache.bin`
- When the refresh token expires, you'll need to re-authenticate via browser
