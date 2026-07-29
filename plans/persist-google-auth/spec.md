# Spec: Persist Google Auth Session Across Page Refreshes

**Date:** 2026-07-29  
**Status:** Approved  

---

## Problem Statement
When users log into their Google account in the internal app and refresh the browser (F5), the app state resets, losing the `accessToken` and `userProfile`. Users must log in again every time they reload the page.

---

## User Stories

- **[P1]** As an internal system user, I want my Google login session to persist when I reload (F5) the web page, so that I don't have to log in again repeatedly.
  Accepted when: Pressing F5 after logging in keeps the user profile visible and the Google Drive upload capability functional without asking for re-authentication (provided the 1-hour token has not expired).

- **[P1]** As a user, I want the system to automatically clear expired tokens from storage upon page reload, so that I am safely prompted to reconnect when my session expires.
  Accepted when: Reloading the page when `expires_at < Date.now()` resets the state to logged out without unexpected API errors.

- **[P1]** As a user, I want clicking "Sign Out" to clear all saved session data from local storage, so that my account is completely disconnected.
  Accepted when: Clicking "Sign Out" removes all stored Google auth tokens and profile data from `localStorage`.

---

## Functional Requirements

1. **FR-01:** On successful Google login, the app must store `access_token`, `userProfile`, and calculated expiration timestamp `expires_at` (`Date.now() + expires_in * 1000`) in `localStorage`.
2. **FR-02:** On app initialization (`useEffect` on mount), the app must check `localStorage`. If valid credentials and an unexpired token exist (`expires_at > Date.now()`), restore `accessToken` and `userProfile` state.
3. **FR-03:** On manual sign out (`handleSignOut`), the app must remove `google_access_token`, `google_user_profile`, and `google_token_expires_at` from `localStorage`.

---

## Non-Functional Requirements

- **Performance:** Session restoration on page mount must complete instantly (< 10ms, synchronous `localStorage` read).
- **Security:** Storage restricted to client-side `localStorage` within the internal web app domain.

---

## Success Criteria

- [ ] Page refresh (F5) within 1 hour of logging in restores the user profile and `accessToken` seamlessly.
- [ ] Google Drive export functions correctly using the restored `accessToken` after an F5 refresh.
- [ ] Clicking "Sign Out" removes stored auth items from `localStorage`.

---

## Out of Scope

- Backend OAuth Authorization Code flow / Refresh token server integration.
- Silent background auto-renewal iframe flows.

---

## Assumptions

- Google Access Token lifetime is 3600 seconds (1 hour).
- Users accept re-authenticating after 1 hour of token expiration.
