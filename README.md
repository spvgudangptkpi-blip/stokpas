# StokPas v4 setup (page outside Apps Script, live camera)

The app page (`index.html`) now runs on a normal HTTPS website, so the phone camera works live.
Apps Script (`Code.gs`) only reads and writes the sheet. Every request must come from a Google
account that signed in on the page and is listed in the **Users** tab.

## 1. Add the Users tab (in the sheet)
1. Add a tab named `Users`.
2. Put `Email` in A1, then one staff Gmail/Google address per row from A2 down.
3. The owner of the Apps Script is always allowed. Removing a row blocks that person within 5 minutes.

## 2. Create a Google sign-in client ID (one time)
1. Open https://console.cloud.google.com/ signed in as the sheet owner, and create a project (for example `StokPas`).
2. **APIs & Services > OAuth consent screen**: choose External, app name `StokPas`, your email as support and developer contact. No scopes need adding. Then click **Publish app** so it's "In production" (it only asks for name and email, so Google doesn't need to review it).
3. **APIs & Services > Credentials > Create credentials > OAuth client ID**: type **Web application**.
   Under **Authorized JavaScript origins** add exactly `https://spvgudangptkpi-blip.github.io` (no path, no slash at the end).
4. Copy the **Client ID** (ends in `.apps.googleusercontent.com`). It isn't secret.

## 3. Update Apps Script
1. Replace `Code.gs` with the new one. `Index.html` can stay. The new deployment doesn't use it.
2. **Project Settings (gear) > Script properties > Add**: `OAUTH_CLIENT_ID` = the client ID from step 2.
3. **Deploy > New deployment > Web app**: Execute as **Me**, Who has access **Anyone**. Click **Deploy** and allow the new permission ("Connect to an external service", used to check Google sign-ins).
4. Copy the Web app URL (ends in `/exec`).

## 4. Fill in the page and put it online
1. In `index.html`, find `API_URL` and `CLIENT_ID` near the top of the script, and paste the two values in.
2. The page is hosted on GitHub Pages from the repo `spvgudangptkpi-blip/stokpas` at **https://spvgudangptkpi-blip.github.io/stokpas/**. Edit `index.html` there (pencil icon on GitHub), or send the two values to Claude. Staff open that address and sign in with Google.
   On a phone they can use "Add to Home Screen" to open it like an app.

## 5. The old link
The old Apps Script deployment keeps working with its old code until you archive it
(**Deploy > Manage deployments > Archive**). Archive it once everyone uses the new address.

## Later code changes
- Server: paste the new `Code.gs`, then **Deploy > Manage deployments > Edit (pencil) > Version: New version > Deploy**. The URL stays the same.
- Page: replace `index.html` in the GitHub repo (Pages updates within a minute or two), keeping your `API_URL` and `CLIENT_ID` values.

## What is protected, and how
- The Apps Script URL is visible in the page code, but it only answers requests that carry a fresh Google sign-in issued for your client ID, from an email in the Users tab. Anything else gets "Please sign in" or "not allowed".
- Sign-ins last about 1 hour. After that the page asks again, usually with one tap.
- Log column B still records the signed-in person's email.
- The script runs as the owner, so staff don't need edit access to the sheet. You can remove their sheet access if you like.
- The page code is public on GitHub Pages. It contains no passwords or keys.
