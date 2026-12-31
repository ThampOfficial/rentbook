# Rentbook

Rental manager for an owner with many rooms across several buildings. Big text, simple screens, and it works as a full-screen Home Screen app on iPhone (iOS 16+) and Android. All the data is kept in the owner's own Google Sheet.

## Files
- `index.html`: the app
- `manifest.webmanifest`, `sw.js`, `icon-*.png`: let it install to the Home Screen and open without internet
- `Code.gs`: the Google Sheet backend (Apps Script)

## Setup (about 10 minutes, one time)

### 1. Google Sheet
1. Sign in to the owner's Google account and create a new Google Sheet named **Rentbook**.
2. Open **Extensions → Apps Script**, delete the sample code, and paste in all of `Code.gs`.
3. On the line `const PIN = 'CHANGE-ME';`, replace CHANGE-ME with a PIN the owner can remember. Save.
4. Click **Deploy → New deployment → ⚙ → Web app**.
   - Execute as: **Me**
   - Who has access: **Anyone**
5. Click **Deploy**, then **Authorize access** (on the "unverified app" warning: Advanced → Go to project).
6. Copy the **Web app URL** (it ends in `/exec`).

The app creates the tabs (Buildings, Tenants, Payments, …) the first time it saves something. Uploaded photos and leases go into a Drive folder called **Rentbook files**. Cover and building photos are shared by link so they can be displayed. Leases and ID copies stay private.

### 2. GitHub Pages
1. Put these files in a repo (for example `ThampOfficial/rentbook`).
2. Go to **Settings → Pages → Deploy from branch → main / root**.
3. The app is then at `https://thampofficial.github.io/rentbook/`.

### 3. On the owner's phone
1. Open the GitHub Pages address in **Safari**, then tap **Share → Add to Home Screen**.
2. Open Rentbook from the new icon, choose **Connect a Google Sheet**, paste the web app URL and type the PIN.

Family members can connect to the same sheet on their own phones and help with the data.

## Rent from email (optional)
Rentbook can read Interac e-Transfer notification emails and mark rent as paid automatically.
1. The e-Transfer emails must arrive in the Gmail account that owns the sheet. Forwarding from another address works too.
2. In the app, go to More → Settings → **Rent from email**, turn it on, and check the "Emails come from" address (default `notify@payments.interac.ca`). Some banks send their own emails; put that address here, separated with `OR`.
3. In Apps Script, choose **setupEmailCheck** in the function menu and press ▶ Run once, then allow Gmail access. From then on Gmail is checked every 15 minutes.

How it decides:
- If the sender's name matches exactly one tenant (their name, or a name in "Names on their e-Transfers"), the payment is recorded automatically and the month is chosen by itself: last month's part-payment is finished first, otherwise this month, or next month if this month is already paid and it is after the 20th.
- Otherwise it goes to **Payments to check** on Home. Once the owner chooses the tenant, that name is learned for next time.
- Each email is used only once. Checked emails get the Gmail label `Rentbook/checked`.

## Updating Code.gs later
Deploy → **Manage deployments** → ✏ → Version: **New version** → Deploy. The URL stays the same.

## Moving data from the old Rentbook (Claude artifact)
In the old app go to Settings → Copy backup, then in the new app go to More → Settings → Paste backup text.
