import http.server
import socketserver
import urllib.parse
import webbrowser
import threading
import os
from datetime import datetime
from typing import Any, Dict, Optional
import requests
import msal

# === 1. CONFIGURATION ===
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
PORT = int(os.getenv("PORT", "5013"))
REDIRECT_URI = f"http://localhost:{PORT}/callback"
# Scopes for API access (used in token acquisition)
SCOPES = ["Presence.Read"]
# Auth URL scopes - include offline_access to get refresh tokens
AUTH_SCOPES = ["offline_access", "Presence.Read"]
# Note: Microsoft Graph access tokens typically expire in 1 hour.
# The refresh token can be used to obtain new access tokens and is long-lived (~180 days).
# Token lifetimes are server-side controlled and cannot be extended from the client.

# shared mutable container for the authorization token result so the
# request handler (running in the server thread) can set it.
token_result: Dict[str, Optional[Dict[str, Any]]] = {"value": None}
# event to signal when a token_result is available (avoid busy-wait)
token_event = threading.Event()

# allow immediate reuse of the port (helps during iterative development)
socketserver.TCPServer.allow_reuse_address = True
TOKEN_CACHE_FILE = ".token-cache.bin"


def load_cache():
    """Load the token cache from disk if it exists."""
    cache = msal.SerializableTokenCache()
    if os.path.exists(TOKEN_CACHE_FILE):
        try:
            with open(TOKEN_CACHE_FILE, "r") as f:
                cache.deserialize(f.read())
        except Exception:
            pass
    return cache


def save_cache(cache):
    """Save the token cache to disk."""
    if cache.has_state_changed:
        try:
            with open(TOKEN_CACHE_FILE, "w") as f:
                f.write(cache.serialize())
        except Exception:
            pass


def print_token_expiration(token):
    """Print token expiration time if available."""
    if isinstance(token, dict):
        # Check for refresh_token_expires_in (in seconds)
        if "refresh_token_expires_in" in token:
            expires_in = token["refresh_token_expires_in"]
            expires_at = datetime.now().timestamp() + expires_in
            expire_datetime = datetime.fromtimestamp(expires_at)
            print(
                f"⏰ Refresh token expires at: {expire_datetime.strftime('%Y-%m-%d %H:%M:%S')}"
            )
        # Check for ext_expires_in (extended expiration)
        elif "ext_expires_in" in token:
            expires_in = token["ext_expires_in"]
            expires_at = datetime.now().timestamp() + expires_in
            expire_datetime = datetime.fromtimestamp(expires_at)
            print(
                f"⏰ Token expires at: {expire_datetime.strftime('%Y-%m-%d %H:%M:%S')}"
            )
        # Fallback to access token expiration
        elif "expires_in" in token:
            expires_in = token["expires_in"]
            expires_at = datetime.now().timestamp() + expires_in
            expire_datetime = datetime.fromtimestamp(expires_at)
            print(
                f"⏰ Access token expires at: {expire_datetime.strftime('%Y-%m-%d %H:%M:%S')}"
            )
            print(
                "   ℹ️  Refresh token expiration (~180 days) is not disclosed by Microsoft"
            )
        elif "exp" in token:
            exp_timestamp = token["exp"]
            expire_datetime = datetime.fromtimestamp(exp_timestamp)
            print(
                f"⏰ Access token expires at: {expire_datetime.strftime('%Y-%m-%d %H:%M:%S')}"
            )
            print(
                "   ℹ️  Refresh token expiration (~180 days) is not disclosed by Microsoft"
            )


class OAuthHandler(http.server.SimpleHTTPRequestHandler):
    def do_GET(self):
        params = urllib.parse.urlparse(self.path)

        if params.path == "/callback":
            query = urllib.parse.parse_qs(params.query)
            if "code" in query:
                code = query["code"][0]

                # Load cache and create app with cache
                cache = load_cache()
                app = msal.PublicClientApplication(
                    CLIENT_ID,
                    authority=f"https://login.microsoftonline.com/{TENANT_ID}",
                    token_cache=cache,
                )

                token = app.acquire_token_by_authorization_code(
                    code, scopes=SCOPES, redirect_uri=REDIRECT_URI
                )

                token_result["value"] = token

                # Save the updated cache (includes refresh token)
                save_cache(cache)

                # signal main thread that token_result is ready
                token_event.set()

                self.send_response(200)
                self.end_headers()
                self.wfile.write(
                    b"You can close this tab now. Authentication complete."
                )
            else:
                self.send_response(400)
                self.end_headers()
                self.wfile.write(b"Auth code missing.")
        else:
            self.send_response(404)
            self.end_headers()


def main():
    # Use the module-level `token_result` so the OAuthHandler can set the
    # authorization token when it receives the callback.

    # Try to use the MSAL token cache for silent authentication
    cache = load_cache()
    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        token_cache=cache,
    )

    # Get accounts from cache - MSAL needs account info for silent acquisition
    accounts = app.get_accounts()

    if accounts:
        print("Found cached account, attempting silent authentication...")
        try:
            # Try silent acquisition with the first account
            token = app.acquire_token_silent(SCOPES, account=accounts[0])
            if token and "access_token" in token:
                print("✅ Successfully authenticated using cached credentials!")
                print_token_expiration(token)
                token_result["value"] = token
                token_event.set()
                # Save cache if it changed
                save_cache(cache)
            else:
                print("Silent authentication failed, will try interactive flow...")
        except Exception as e:
            print(
                f"Error during silent authentication: {e}, will try interactive flow..."
            )

    # If we already have a token from cache, skip the interactive flow
    if token_result["value"] is not None:
        token = token_result["value"]
        if isinstance(token, dict) and "access_token" in token:
            access_token = token["access_token"]
            headers = {"Authorization": f"Bearer {access_token}"}
            resp = requests.get(
                "https://graph.microsoft.com/v1.0/me/presence", headers=headers
            )
            print("\nPresence API Response:")
            print(resp.json())
            return

    def start_server():
        try:
            with socketserver.TCPServer(("", PORT), OAuthHandler) as httpd:
                httpd.handle_request()
        except OSError as e:
            # port already in use or other bind error; surface a helpful message
            print(f"Failed to bind HTTP server on port {PORT}: {e}")
            token_result["value"] = {"error": f"server_bind_failed: {e}"}
            token_event.set()

    # Start webserver
    server_thread = threading.Thread(target=start_server, daemon=True)
    server_thread.start()

    # Build auth URL & open browser - URL-encode the scopes properly
    # Use AUTH_SCOPES which includes offline_access to request refresh tokens
    # Add prompt=consent to force re-authentication and potentially get longer-lived tokens
    auth_url = (
        f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/authorize"
        f"?client_id={CLIENT_ID}"
        f"&response_type=code"
        f"&redirect_uri={urllib.parse.quote(REDIRECT_URI)}"
        f"&response_mode=query"
        f"&scope={urllib.parse.quote(' '.join(AUTH_SCOPES))}"
        f"&prompt=consent"
    )

    print("Opening browser for login...")
    webbrowser.open(auth_url)

    # Wait for token to arrive (token_event avoids busy-looping)
    try:
        token_event.wait()
    except KeyboardInterrupt:
        print("Interrupted while waiting for token; exiting.")
        return

    token = token_result["value"]

    if isinstance(token, dict) and "access_token" in token:
        print("✅ Logged in successfully!")
        print_token_expiration(token)
        access_token = token["access_token"]

        headers = {"Authorization": f"Bearer {access_token}"}
        resp = requests.get(
            "https://graph.microsoft.com/v1.0/me/presence", headers=headers
        )

        print("\nPresence API Response:")
        print(resp.json())
    else:
        print("❌ Failed to get token:")
        print(token)


if __name__ == "__main__":
    main()
