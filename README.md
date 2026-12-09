# Remove External Participants — Outlook Add-in

An Office Web Add-in (`Office.js`) that adds two buttons to the Outlook **Message Compose** toolbar:

1. **Remove External**: One-click action that removes all recipients outside your configured **Internal Domains** from **To**, **CC**, and **BCC**.
2. **Internal Domains**: Opens a Task Pane to manage your trusted internal domains (auto-initialized from your own email domain on first use), toggle subdomain matching (enabled by default), and toggle keeping unresolved recipients.

A single `manifest.xml` supports **Outlook on the Web (OWA)**, **New Outlook for Windows**, **Classic Outlook for Windows**, and **Outlook for Mac**.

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
