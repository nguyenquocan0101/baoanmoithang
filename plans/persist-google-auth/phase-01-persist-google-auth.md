# Phase 1: Persist Google Auth State in localStorage

## Goal
Persist Google login access token and user profile in `localStorage` so that refreshing the browser (F5) maintains the logged-in session for up to 1 hour (token validity duration).

## Target Files
- `src/App.jsx`

## Implementation Steps
1. Define constants for storage keys (`STORAGE_KEY_TOKEN`, `STORAGE_KEY_PROFILE`, `STORAGE_KEY_EXPIRES`).
2. Update state initialization / `useEffect` in `App.jsx` to load initial auth state from `localStorage` if unexpired (`expires_at > Date.now()`).
3. Update `handleGoogleLogin` to set items in `localStorage` when login succeeds:
   - `google_access_token`: `authRes.access_token`
   - `google_user_profile`: `JSON.stringify(profile)`
   - `google_token_expires_at`: `Date.now() + (authRes.expires_in || 3600) * 1000`
4. Update `handleSignOut` to remove items from `localStorage`.

## Verification
- Test manual login & F5 refresh in browser.
- Verify sign out clears storage.
