# Plan: Persist Google Auth Session Across Page Refreshes

Mode: --fast
Risk: normal — Persisting client-side Google auth tokens in localStorage across page reloads.

## Overview
This plan implements client-side session persistence for Google OAuth tokens in `localStorage`. When the user logs in, `access_token`, `userProfile`, and token `expires_at` timestamp are saved to `localStorage`. On app mount (`useEffect`), the app reads these values and restores the session if the token is still valid. On sign out, stored session items are cleared.

## Phased Approach

### - [x] Phase 1: Storage Helpers and State Initialization
- Save `access_token`, `userProfile`, and `expires_at` to `localStorage` upon successful login in `handleGoogleLogin`.
- Read and restore `accessToken` and `userProfile` on app initialization (`useEffect`) if `expires_at > Date.now()`. If expired, clear stale items.
- Remove stored keys on manual logout in `handleSignOut`.

## Session Notes
<!-- Updated by cook automatically — do not edit manually -->

**Last active:** 2026-07-29 15:18
**Phase in progress:** phase-01-persist-google-auth (Completed)
**Status:** Completed Phase 1 implementation in src/App.jsx

### Decisions made this session
- Stored `google_access_token`, `google_user_profile`, and `google_token_expires_at` in `localStorage`.
- Handled token expiration by checking `expires_at > Date.now()` on mount; automatically cleared stale keys if expired.

### Next immediate action
Verify functionality in browser.

## Verification Plan
- Login via Google button -> Check `localStorage` has `google_access_token`, `google_user_profile`, `google_token_expires_at`.
- Press F5 -> Verify user remains logged in and avatar/name is displayed.
- Click "Đăng xuất" -> Verify `localStorage` keys are deleted and UI returns to logged-out state.
