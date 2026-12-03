# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [2.5.2] - 2026-12-03

### Changed
- Record the SDK upload-retry row; the retry policy and its bound test are already in place.

## [2.5.1] - 2026-12-03

### Changed
- Require scion-sdk 0.14.1. The server starts under the SDK's served-security profile and its owner-approval check.

## [2.3.10] - 2026-11-12

### Changed
- Serve one typed `microsoft_<operation>` tool per Graph operation; the 36 action-routed tool modules (`action` plus `params_json`) are removed.
- Authorize every call by tool name only; the `action` argument no longer selects the policy tier.
- `submit_windows_action` parameter `action` is now `companion_action`.
- Declare tool-use contracts, links, data locations, business roles, role prompts and per-domain skills.
- Require `scion-sdk>=0.10.1,<1.0.0` and use `build_http_client`.

## [2.3.9] - 2026-10-30

### Changed
- Require `scion-sdk>=0.6.4,<0.7.0`; `uv.lock` relocked.

## [2.3.6] - 2026-10-26

### Added
- Package the Microsoft Agent development skill and publish source-backed spec delivery through the canonical Pages workflow.

## [0.15.0] - 2026-05-22

### Added
- Created complete test suite including `test_auth_coverage.py` and `test_mcp_comprehensive.py` to cover authentication managers, token serializations, and all 36 dynamic Microsoft Graph MCP tools.
- Integrated `generate_sdd_handoff.py` and `generate_report.py` to enable automated architectural and code quality feedback.
- Documented all missing environment variables (`OIDC_CLIENT_ID`, `AUDIENCE`, etc.) in `.env.example` and the `README.md`.
- Implemented `CONCEPT:ECO-4.1` markers in source files and unit tests for 100% Concept Traceability.

### Changed
- Refactored `FALLBACK_DIR` in `microsoft_agent/auth.py` from `~/.microsoft-agent` to follow the **XDG Base Directory specification** (`~/.local/share/microsoft-agent`), including auto-migration logic from old token directories to preserve credentials.
- Updated `msgraph-sdk` dependency to `1.58.0` in package configurations to use the latest API stability fixes.

### Security
- Verified keyring token cache credential handling and mitigated potential credential exposure warnings.
