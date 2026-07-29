# Brainstorm: Persist Google Auth Session Across Page Refreshes

**Date:** 2026-07-29

## Ideas Explored
1. **Option 1 (Chosen): Persist Access Token & User Profile in `localStorage`** — Save token, user info, and expiration timestamp on login; restore on app mount/F5 refresh.
2. **Option 2: `localStorage` + Silent Token Refresh** — Automatically request a new token silently before or upon expiration using Google Identity Services.
3. **Option 3: Separate Session Identity and Action Tokens** — Use Google One Tap for long-term user profile display, and prompt for Drive Access Token on-demand when uploading.
4. **Option 4: OAuth Authorization Code Flow with Refresh Token** — Switch to server-assisted OAuth flow to receive a long-lived Refresh Token (valid for months/years).

## User's Direction
The user selected **Option 1 (Persist in `localStorage`)** because it is the simplest to implement, requires no backend, and immediately solves the pain point of losing login state upon pressing F5.

## Open Questions
- None. Requirements are clear and scoped to client-side persistence in `localStorage`.

## Risks
- Token expiration: Google Access Tokens expire after 1 hour (3600s). If a user stays on the page longer than 1 hour without refreshing or re-authenticating, an API call to Drive may fail due to an expired token, requiring re-login.
