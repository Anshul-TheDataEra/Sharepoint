# Storage Check — What We Need From You

To run a storage check on your Microsoft 365 / SharePoint environment, we need read‑only access so we can measure how much storage your document versions are consuming and estimate the savings from archiving old versions to low‑cost cloud storage.

Below is everything we need from your side. Most of it is a one‑time setup done by your **Microsoft 365 / Azure administrator** (Global Admin or Application Admin).

---

## 1. What the Storage Check does

- Scans your SharePoint document libraries.
- Counts file versions and measures the storage each one uses.
- Reports total storage consumed, and how much sits in **old versions** (the biggest source of hidden storage cost).
- Estimates the monthly / yearly savings from archiving those old versions to Azure cool storage.

**It is read‑only for the check.** Nothing is deleted, moved, or modified during the storage check.

---

## 2. What we need you to provide

### A. An Azure AD (Entra ID) App Registration

Your admin creates a single app registration in **Microsoft Entra ID** (Azure AD) and shares three values with us:

| Item | What it is | Where to find it |
|------|-----------|------------------|
| **Tenant ID** | Your Microsoft 365 tenant identifier | Entra ID → Overview |
| **Client ID (Application ID)** | The ID of the app registration you create | App registration → Overview |
| **Client Secret** | A secret we use to authenticate | App registration → Certificates & secrets → New client secret |

> Please send the **Client Secret** through a secure channel (e.g. a password manager share link), **not** plain email.

### B. Microsoft Graph API permissions (granted with admin consent)

On that same app registration, grant these **Application** permissions and click **"Grant admin consent"**:

| Permission | Type | Why we need it |
|-----------|------|----------------|
| `Sites.Read.All` | Application | Read SharePoint sites and document libraries |
| `Files.Read.All` | Application | Read files and their version history / sizes |
| `Reports.Read.All` | Application | Read tenant storage & usage reports |
| `Organization.Read.All` | Application | Read licensed seat counts so we can calculate your **correct storage quota** (1 TB base + 10 GB per E3/E5 seat). Without it, the report falls back to the base 1 TB and under‑reports your real quota. |

> These are **read‑only** permissions for the storage check. (If you later approve the archiving feature, we will request `Sites.ReadWrite.All` / `Files.ReadWrite.All` separately — but that is **not** needed for the check.)

### C. SharePoint site details

- **SharePoint hostname** — e.g. `yourcompany.sharepoint.com`
- **Site path(s)** to check — e.g. `/sites/YourSiteName`
  (or tell us "the whole tenant" and we'll enumerate the sites the app can see)

### D. A named contact

- One admin/IT contact we can reach during setup to confirm consent was granted and to troubleshoot access.

---

## 3. Step‑by‑step for your Azure administrator

1. Go to **Microsoft Entra admin center** → **App registrations** → **New registration**.
   - Name: e.g. `Storage-Check-App`
   - Supported account types: *Accounts in this organizational directory only*
   - Register.
2. Copy the **Application (client) ID** and **Directory (tenant) ID** from the Overview page.
3. Go to **Certificates & secrets** → **New client secret** → set expiry (e.g. 6–12 months) → copy the **secret value** immediately.
4. Go to **API permissions** → **Add a permission** → **Microsoft Graph** → **Application permissions**, and add:
   - `Sites.Read.All`
   - `Files.Read.All`
   - `Reports.Read.All`
   - `Organization.Read.All`
5. Click **Grant admin consent for &lt;your tenant&gt;** (green check must appear next to **each** permission — including `Organization.Read.All`).
6. Securely send us: **Tenant ID**, **Client ID**, **Client Secret**, and the **SharePoint hostname + site path(s)**.
7. **Turn off report name concealment** (see section 4 below) so site and owner names appear in the report instead of "Anonymised".

---

## 4. One tenant setting to change — show real names in reports

By default, Microsoft 365 **conceals user, group, and site names** in usage reports. If this stays on, your storage report will show sites and owners as **"Anonymised"** instead of real names, which makes the results much harder to act on.

To show real names:

1. Go to **Microsoft 365 Admin Center** → **Settings** → **Org settings** → **Reports**.
2. **Uncheck** "Display concealed user, group, and site names in all reports."
3. Save.

> This is a tenant‑level admin toggle (Global Admin). You can turn it back on after the check if you prefer.

---

## 5. Security & scope notes

- Access is **read‑only** for the storage check — no data is changed.
- We only read **file metadata** (names, sizes, version counts, dates) and storage usage reports — we do not need to open or exfiltrate file contents to produce the storage report.
- You can **revoke access at any time** by deleting the client secret or the app registration.
- All credentials are stored securely on our side and used only for your environment.

---

## 6. What you get back

A storage report showing:

- Total SharePoint storage in use
- Storage locked up in old file versions
- Estimated monthly and yearly savings from archiving old versions
- A recommendation on next steps

---

**Questions?** Reply to this document or contact us and we'll walk your admin through the setup on a short call.
