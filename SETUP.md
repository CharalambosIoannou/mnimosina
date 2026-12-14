# Μνημόσυνα app: setup

App address: **https://charalambosioannou.github.io/mnimosina/**

The app (this repository, hosted free on GitHub Pages) reads and writes the Google Sheet through
the Apps Script web app. Only people listed in the sheet's **Recipients** tab with `AppAccess = Y`
can sign in. No data and no passwords are stored in this repository.

Three one-time steps are left. Each takes about 5 minutes.

---

## Step A. Google sign-in key (Client ID)

Use the Google account that owns the sheet.

1. Open https://console.cloud.google.com/ and accept the terms if asked.
2. Top bar → project picker → **New project** → name `Mnimosina` → **Create**. Make sure it is selected.
3. Menu → **Google Auth Platform** (or search "OAuth consent") → **Get started**:
   - App name: `Μνημόσυνα`, User support email: your email → Next
   - Audience: **External** → Next
   - Contact email: your email → Next → tick the agreement → **Create**
4. Left menu **Audience** → **Publish app** → Confirm.
   (Only name and email are requested, so Google does not need to review it. Without this,
   only "test users" you list there could sign in.)
5. Left menu **Clients** → **Create client**:
   - Application type: **Web application**, Name: `Mnimosina app`
   - Authorized JavaScript origins → **Add URI** → `https://charalambosioannou.github.io`
   - **Create**, then copy the **Client ID** (ends in `.apps.googleusercontent.com`).

## Step B. Apps Script: add the API and publish it

1. Open the Μνημόσυνα sheet → **Extensions → Apps Script**.
2. **Code.gs**: replace everything with the new
   [apps-script/Code.gs](apps-script/Code.gs) (adds the Αυστηροί / Βασικοί / Κανένας setting). Save.
3. **+ → Script**, name it `Api`, paste [apps-script/Api.gs](apps-script/Api.gs). Save.
4. In the sheet, **Settings** tab, add a row: Key `AppClientId`, Value = the Client ID from step A.
5. In Apps Script: **Deploy → New deployment** → gear icon → **Web app**:
   - Description: `app`
   - Execute as: **Me**
   - Who has access: **Anyone**
   - **Deploy** → **Authorize access** → choose your account → *Advanced* → *Go to … (unsafe)* → **Allow**
     (this is your own script; it now also asks to "connect to an external service", which it uses
     to check Google sign-ins).
6. Copy the **Web app URL** (ends in `/exec`).

"Anyone" only means the address answers requests: every request must carry a valid Google sign-in
of someone in the Recipients tab, otherwise it is refused.

## Step C. Connect the app

Put both values in [config.js](config.js) (`apiUrl` = Web app URL, `clientId` = Client ID) and commit.
GitHub Pages updates in about a minute.

---

## Using it

- Open https://charalambosioannou.github.io/mnimosina/ and tap **Sign in with Google**.
- **iPhone**: in Safari, Share → **Add to Home Screen**.
- **Android**: in Chrome, ⋮ menu → **Install app** (or Add to Home screen).
- **Computer**: Chrome/Edge show an install icon in the address bar; or just bookmark it.
- Sign-in lasts 120 days per device. Sign out in Ρυθμίσεις.

## Giving someone access

Ρυθμίσεις → Παραλήπτες και πρόσβαση → **+ Προσθήκη ατόμου**, with their Google (Gmail) address.
Switch "Πρόσβαση στην εφαρμογή" off to remove access; "Λαμβάνει email" controls reminders.

## After changing the Apps Script code later

Deploy → **Manage deployments** → pencil → Version: **New version** → Deploy.
The Web app URL stays the same.
