# Google Sheet Item Manager

This is a Google Apps Script project that manages item information in a Google Sheet. It automatically fetches data from external sources and provides a simple web API to access the sheet's content.

## Features

- Automatically fetches item data and updates a Google Sheet.
- Provides a JSON and JSONP web API to read the data.
- Includes a local testing setup using Vitest.
- Easy to build and deploy with npm scripts.
- Provides an OpenAPI specification in `openapi.yaml`.

## How it Works

There are two main functions in this script:

### `crawlRoom()`

This function can be run manually or on a schedule (as a time-based trigger in Google Apps Script). It fetches item information from several web APIs. It then organizes the data—like the item's name, price, image, and URL—and writes it to a sheet named "room" in your Google Sheet.

### `doGet()`

This function works as a web API. When you access the script's deployment URL, it reads data from multiple sheets (`room`, `workman`, `variety`, `others`). It returns all the data combined into a single JSON object. It also supports JSONP callbacks if you add a `?callback=myFunction` parameter to the URL.

## API Specification

An OpenAPI 3.0 specification is available in [`openapi.yaml`](openapi.yaml). It documents the `doGet()` endpoint, including the optional `callback` parameter for JSONP responses. The deployed web app URL is not published here.

## Local Development

This project uses Node.js and npm for local testing and building.

### Setup

1.  Clone this repository to your computer.
2.  Install the necessary developer packages by running:
    ```bash
    npm install
    ```

### Available Scripts

-   **Run tests:**
    ```bash
    npm test
    ```
    This command runs all tests with Vitest and shows a code coverage report.

-   **Build the script for deployment:**
    ```bash
    npm run build
    ```
    This command takes the source modules listed in `src/Code.js` and creates a Google Apps Script compatible file at `dist/Code.gs`.

-   **Deploy the script:**
    ```bash
    npm run deploy
    ```
    This command uses `clasp` to upload the contents of the `dist/` folder to your Google Apps Script project. You must have `clasp` installed and configured for this to work.

## Script properties

- `AVAILABLE_GMAILS`: comma-separated emails allowed to use the
  admin API.
- `GOOGLE_OAUTH_CLIENT_ID`: OAuth client ID the Google ID token
  must target. ID tokens are verified locally (RS256 signature
  against Google's published keys, plus issuer, audience, expiry,
  verified email, and the allowlist; no tokeninfo call), so a
  normal sign-in spends no UrlFetch quota.
- `GOOGLE_JWKS_JSON` (optional): cached Google signing keys
  (JWKS, about 1 KB). Without it an embedded snapshot serves;
  only a token with an unknown `kid` (key rotation) fetches
  `https://www.googleapis.com/oauth2/v3/certs` once through the
  metered fetch wrapper and caches the result here, and a failed
  fetch refuses the sign-in.
- `URLFETCH_STATS_TOKEN`: dedicated stats-only token for
  `action=urlfetch_stats` (POST `token` field). It opens nothing
  else and fails closed while unset; owner session / ID-token auth
  keeps working. The value is never committed; set it per project
  (staging and production) after merge/deploy.
- `ROOM_USER_ID`: Rakuten ROOM user ID. `crawlRoom` fetches
  collections and collects directly from the Rakuten ROOM API
  (`https://room.rakuten.co.jp/api/...`). The value is not in this
  repository, so it is set in the Apps Script project's script
  properties.
- `DATA_BASE_URL`: base URL of the home data server that hosts
  `collections.json` and `collects_<id>.json`. `crawlRoom` uses it
  only as a fallback when the direct ROOM API fetch fails (or
  `ROOM_USER_ID` is unset). The value is private and is not in this
  repository, so it is set in the Apps Script project's script
  properties.

## Staging environment

A separate staging deployment of this script can be pointed at a dummy
spreadsheet by setting a script property on the staging project:

- `SPREADSHEET_ID`: the staging spreadsheet (same sheet names and
  headers as production, dummy rows only). When unset, the built-in
  production spreadsheet ID is used and behavior is identical to
  production.

The staging project has no triggers (in particular, `crawlRoom` never
runs there) and does not need the `DATA_BASE_URL` or `ROOM_USER_ID`
properties.
