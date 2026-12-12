# Remove External Participants — Outlook Add-in

An Office Web Add-in (`Office.js`) with two buttons on the Outlook **Message Compose** toolbar:

1. **Remove External**: Removes resolved addresses outside your configured **Internal Domains** from **To**, **CC**, and **BCC**. Resolve pending names before running cleanup. Outlook exposes only resolved recipients. Cleanup flags recognized internal distribution lists for review and reports which fields need review if it cannot verify an update.
2. **Internal Domains**: Opens a Task Pane to manage your trusted internal domains (auto-initialized from your own email domain on first use) and toggle subdomain matching (enabled by default).

From a received message, select **Internal Guard → Reply Internally**. This starts the reply immediately. Microsoft may ask you to sign in or grant permission. The add-in keeps eligible reply-all recipients in To and CC based on the same domain settings, and excludes known distribution lists and BCC recipients. It saves the reply in the original conversation and attempts to open it for review. If it doesn't open in compose mode, edit it from **Drafts**. You send it from Outlook when you're ready.

A single `manifest.xml` supports **Outlook on the Web (OWA)**, **New Outlook for Windows**, **Classic Outlook for Windows**, and **Outlook for Mac**.

---

## Check internal messages before sending

Deploy the updated build and install manifest **1.2.0.0** or later. For organization-wide use, have an administrator deploy the add-in. The check requires Outlook Smart Alerts and Purview sensitivity labels (Mailbox 1.13). Older clients retain the existing ribbon commands.

In **Internal Domains ? Before sending**, select your organization's internal sensitivity label. The default is **Off**. This setting is independent of the label applied by **Remove External**.

When you send a message with that exact label, Internal Guard checks To, Cc, and Bcc against your internal domains and subdomain setting. It stops sending and identifies affected fields without editing the draft. Remove external addresses and send again. With the check enabled, a failed label or recipient read also stops sending.

Outlook exposes resolved addresses only. Resolve names first and review distribution list membership separately. The check uses [Smart Alerts soft block](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/onmessagesend-onappointmentsend-events), so Outlook may allow sending if the add-in is unavailable.

## Sideloaded manifest updates

Opening **Internal Domains** checks GitHub Pages for an updated manifest at most once every 24 hours in the add-in's browser storage. A banner offers the published manifest when it is newer. Download it and sideload it in Outlook to update the ribbon. The deployment build publishes the manifest and version metadata together. When changing `<Version>`, update the `manifestVersion` parameter in all three Internal Domains URLs.

For a Marketplace submission, add `&amp;updateChannel=marketplace` after `manifestVersion` in all three Internal Domains URLs to use Microsoft's update notifications.

---

## Enable Reply Internally

Reply Internally uses a Microsoft 365 work or school mailbox and Microsoft Graph. Configure it with a Microsoft Entra application registration:

1. Add a **Single-page application** redirect URI of `https://chiragsanghavi.github.io/outlook-internal-guard/src/taskpane/reply-auth.html` for GitHub Pages. For local development, also register `https://localhost:3000/src/taskpane/reply-auth.html` and use localhost URLs in a local copy of the manifest.
2. Add the delegated Microsoft Graph permission `Mail.ReadWrite`. Grant consent according to your tenant's policy.
3. Set the GitHub Actions repository variable `VITE_REPLY_INTERNAL_CLIENT_ID` to the registration's application (client) ID. For local development, put the same variable in `.env.local`. Use a deployment or development build that includes the variable, then sideload the updated manifest. The app uses a public client ID and does not require a client secret.

The first version targets the user's own mailbox. Validate sign-in and draft opening in the Outlook clients you deploy to.

---

## Local Development

1. **Install dependencies**:
   ```bash
   npm install
   ```

2. **Trust the local HTTPS certificate** (required by Outlook for `https://localhost:3000`):
   ```bash
   npx office-addin-dev-certs install
   ```

3. **Start the dev server**:
   ```bash
   npm run dev
   ```

4. **Run unit tests & build**:
   ```bash
   npm test
   npm run build
   npm run validate:manifest
   ```

---

## Sideloading the Add-in

### Outlook on the Web (OWA) — Recommended Starting Point
1. Open [Outlook on the Web](https://outlook.office.com) and start composing a new email (or click **Apps / Get Add-ins**).
2. In the compose toolbar, click **Apps** → **Manage your apps** (or visit `https://aka.ms/olksideload`).
3. Go to **My add-ins** → **Custom Addins** → **Add a custom add-in** → **Add from file...**.
4. Select `manifest.xml` from this repository.
5. Open a **New mail** compose window — you will see **Remove External** and **Internal Domains** in the compose toolbar (under **Internal Guard**).

### New Outlook for Windows
1. Open `https://aka.ms/olksideload` in your browser (or via **Apps** → **Manage your apps** in New Outlook).
2. Under **My add-ins** → **Custom Addins**, upload `manifest.xml`.
3. Restart or refresh New Outlook and open a compose window.

### Classic Outlook for Windows
1. Go to **File** → **Manage Add-ins** (opens OWA add-in management) or **Home** → **Get Add-ins** → **My add-ins** → **Add a custom add-in** → **Add from file...**.
2. Select `manifest.xml`.
