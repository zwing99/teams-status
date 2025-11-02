This repository is a tiny CLI-style project (exposed as the `teams-status` script) that uses MSAL to obtain Microsoft Graph presence information.

Quick orientation
- Main entry point: `src/teams_status/__init__.py` — `main()` starts a temporary local HTTP server, directs the user to Azure OAuth, and then calls the Graph presence API.
- Packaging / metadata: `pyproject.toml` (project scripts, dependencies). The project uses `uv` for dependency management and building.
- Dev commands (use `uv`):
  - Add deps: `uv add <pkg>` (the repo already lists `msal` and `requests` in `pyproject.toml`).
  - Sync/install: `uv sync` to ensure the environment has packages available.
  - Run inside uv-managed environment: `uv run python -c "import sys; sys.path.insert(0, 'src'); import teams_status; teams_status.main()"`

uv-specific workflow (important)
- This repository uses uv as the primary package manager + runner. Use `uv` for all dependency and runtime actions to ensure a reproducible environment.
- Common commands you will need:
  - `uv add <pkg>` — add a dependency to `pyproject.toml` and prepare it for installation (e.g. `uv add requests msal`).
  - `uv sync` — install packages into the uv-managed environment and ensure the runtime matches `pyproject.toml`.
  - `uv run <command>` — run a command inside the uv-managed environment. Examples:
    - `uv run teams-status` — run the packaged CLI entry point (exposed by `pyproject.toml` as `teams-status = "teams_status:main"`).
    - `uv run python -c "import sys; sys.path.insert(0, 'src'); import teams_status; teams_status.main()"` — run the main function without installing the package.
    - `uv run python -m pip list` — inspect installed packages in the uv environment.
  - `uv lock` / `uv export` — update or export the lockfile if you change dependencies.

- Notes and gotchas:
  - Always use `uv run` when executing the project to ensure the correct interpreter and installed packages are used; importing from `src/` without `uv run` can lead to missing dependencies in other environments.
  - The build backend is `uv_build` (see `pyproject.toml`), so packaging or build-related commands should be run via `uv`.
  - For quick iterative tests, monkeypatch `webbrowser.open` or simulate callbacks instead of opening a real browser when running `teams_status.main()` under `uv run`.

What the code cares about
- OAuth flow: the code starts a local server on port `5013` (see `PORT`) and expects a callback at `/callback`. The handler `OAuthHandler` extracts the authorization `code` and calls `msal.PublicClientApplication.acquire_token_by_authorization_code`.
- Token persistence: a refresh token file `.refresh-token.txt` is read on startup (`read_refresh_token`) and written with `write_refresh_token` (best-effort). Agents should preserve this behavior if modifying auth flows.
- Config values are hard-coded in `src/teams_status/__init__.py` (TENANT_ID, CLIENT_ID, CLIENT_SECRET, USER_ID, PORT). Avoid unintentionally committing secrets — consider moving to env vars.

Project conventions and useful patterns
- Single-file CLI: most behavior lives in `src/teams_status/__init__.py`. Changes here should be lightweight and well-tested.
- Threading and inter-thread communication: `token_result` is a module-level mutable dict used as a simple shared container between the HTTP handler thread and `main()`. When refactoring, prefer `threading.Event()` or a synchronized queue rather than busy-waiting.
- Minimal I/O for tokens: reading/writing `.refresh-token.txt` is best-effort and silent on errors. If you change file handling, keep the simple semantics: no crash on missing file; treat contents as opaque refresh token string.

Integration points / external deps
- MSAL (`msal`) and HTTP calls via `requests` are the main external dependencies. Tests and local runs commonly mock these.
- OAuth redirect is local (http://localhost:5013/callback) — tests should avoid opening a real browser; patch `webbrowser.open` when running programmatically.

Suggested guidance for AI agents
- Do not hard-code secrets into commits; if you need credential values for tests, use fixtures or environment injection.
- When modifying auth flows, preserve or intentionally improve the existing refresh-token file semantics: read on startup, write on successful interactive flow, tolerate failures.
- Replace the busy-wait loop (`while token_result['value'] is None: pass`) with `threading.Event()` to avoid high CPU usage. If you do this change, update any tests or scripts that simulate callback by setting `token_result`.
- Keep changes small and runnable under `uv run` — the project already provides `pyproject.toml` and `uv`-managed environment. Use `uv run python -c "..."` for quick verification.

Files to inspect for related logic
- `src/teams_status/__init__.py` — core logic
- `pyproject.toml` — dependencies and script entry point
- `README.md` — currently empty; consider adding user-facing run instructions here if you change CLI behavior.

If anything in this instruction set is unclear or you want different conventions (for example, storing tokens in OS keychain or switching to a proper CLI framework), tell me which direction and I'll update this file.
