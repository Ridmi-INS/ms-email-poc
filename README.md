# MS Email POC

Proof of concept for reading incoming emails via Microsoft Graph API webhooks and linking them to matters based on the subject line format `[Matter:XXXXX]`.

There are two implementations — standard and rich notifications. Both are independent and can run side by side.

## How It Works

### Standard Flow (port 3001)

1. User connects their Microsoft account via OAuth — app stores a refresh token
2. App creates webhook subscriptions on inbox, junk, and sent items
3. MS Graph sends a notification with the message ID when a new email arrives
4. App calls `GET /me/messages/{id}` to fetch the full email content
5. Matter ID is resolved from the subject tag or an existing thread in the database
6. Email is saved to `matter_communications` and linked to that matter

### Rich Notifications Flow (port 3002)

Same as above, except:

- The subscription includes `includeResourceData: true` and a `$select` of required fields
- MS Graph encrypts the email data and embeds it directly in the notification payload
- No secondary API call needed — the webhook decrypts and processes the data inline

> **Note:** The `$filter=contains(subject,'[Matter:')` on the subscription resource has no effect for the standard flow — MS Graph ignores it for `created` change types without `includeResourceData`. Filtering is done in the webhook handler. For the rich flow, the filter is applied by MS Graph before sending the notification.

---

## Matter Linking

Emails are linked to matters using two mechanisms in priority order:

1. **Subject tag** — `[Matter:08067]` anywhere in the subject. Works for new threads and replies where the subject is preserved.
2. **Thread lookup** — if no subject tag is found, the `conversationId` is checked against the database. If a previous message in that thread was already linked to a matter, the same matter ID is reused automatically.

This means replies that strip or edit the subject tag are still linked correctly as long as at least one message in the thread was tagged.

Sent items are subscribed alongside inbox and junk so the full thread — both inbound replies from clients and outbound replies from your account — is captured and stored.

---

## Matter Email Format

Outbound emails sent from the app should use this subject format:

```
[Matter:08067] Contract of Sale - 11-25 Croyden Road
```

When a client replies, their email client preserves the subject:

```
Re: [Matter:08067] Contract of Sale - 11-25 Croyden Road
```

The webhook picks this up and extracts `08067` as the matter ID.

---

## Database Schema

```sql
matter_communications
  id               SERIAL PRIMARY KEY
  matter_id        VARCHAR(20)   -- e.g. 08067
  conversation_id  VARCHAR(255)  -- MS Graph conversationId (indexed)
  message_id       VARCHAR(255)  -- MS Graph message ID (unique)
  direction        VARCHAR(10)   -- 'inbound' or 'outbound'
  from_address     VARCHAR(255)
  subject          TEXT
  body_preview     TEXT
  received_at      TIMESTAMPTZ
  created_at       TIMESTAMPTZ
```

---

## Prerequisites

- Node.js 18+
- PostgreSQL (running locally or remotely)
- [ngrok](https://ngrok.com/download) (to expose local server for webhook notifications)
- A personal Microsoft/Outlook account (`@outlook.com`) or a work Microsoft 365 account
- Access to Azure portal to create an App Registration

---

## Step 1 — Azure App Registration

Do this once before anything else.

1. Go to [portal.azure.com](https://portal.azure.com)
2. Navigate to **Azure Active Directory → App Registrations → New Registration**
3. Fill in:
   - Name: `ms-email-poc`
   - Supported account types: `Accounts in any organizational directory and personal Microsoft accounts`
   - Redirect URI: `http://localhost:3001/callback`
4. Click **Register**
5. Copy the **Application (client) ID**
6. Go to **Certificates & Secrets → New client secret** → copy the **Client Secret** (shown only once)
7. Go to **API Permissions → Add a permission → Microsoft Graph → Delegated permissions** and add:
   - `User.Read`
   - `Mail.Read`
   - `Mail.Send`
   - `offline_access`
8. Click **Grant admin consent for your org** (optional for personal accounts)

---

## Step 2 — Environment Setup

```bash
cd ms-email-poc
cp .env.example .env
```

Fill in `.env`:

```
# Azure / MS Graph
MS_CLIENT_ID=        ← Application (client) ID from Azure
MS_CLIENT_SECRET=    ← Client secret from Azure
MS_TENANT_ID=common
MS_REDIRECT_URI=http://localhost:3001/callback
MS_TOKEN_ENDPOINT=https://login.microsoftonline.com/common/oauth2/v2.0/token

# Standard flow
PORT=3001
WEBHOOK_URL=         ← filled in Step 5

# Rich notifications flow
PORT_RICH=3002
WEBHOOK_RICH_URL=    ← filled in Step 5R

# PostgreSQL
DB_HOST=localhost
DB_PORT=5432
DB_NAME=ms_email_poc
DB_USER=
DB_PASSWORD=
```

Leave `MS_REFRESH_TOKEN`, `WEBHOOK_URL`, and `WEBHOOK_RICH_URL` blank for now.

---

## Step 3 — Install Dependencies

```bash
npm install
```

---

## Step 4 — Get a Refresh Token (run once)

```bash
npm run oauth
```

Open **http://localhost:3001/login** in your browser, log in with your Outlook/Microsoft account, and grant the requested permissions.

Once done, the terminal prints your refresh token. Stop this server (`Ctrl+C`) and add the token to `.env`:

```
MS_REFRESH_TOKEN=eyJ0eXAiOiJKV1Q...
```

---

## Step 5 — Run Database Migration (run once)

Create the `matter_communications` table:

```bash
npm run migrate
```

---

## Standard Flow (Steps 6–10)

### Step 6 — Expose Local Server with ngrok

```bash
ngrok http 3001
```

Copy the `https://` forwarding URL and add to `.env`:

```
WEBHOOK_URL=https://abc123.ngrok.io/webhook
```

### Step 7 — Start the Webhook Server

```bash
npm run dev
```

### Step 8 — Create the Webhook Subscriptions

```bash
npm run subscribe
```

This creates three subscriptions — inbox, junk, and sent items. IDs are saved to `subscriptions.json`.

### Step 9 — Test It

Send an email to your connected Outlook account with a subject containing `[Matter:XXXXX]`:

```
Subject: [Matter:08067] Test email
```

The webhook server terminal should print:

```
New email notification received. Message ID: AAMkAGI...

  Subject:   [Matter:08067] Test email
  From:      someone@gmail.com
  Received:  2026-06-24T10:00:00Z
  Matter ID: 08067
  Direction: inbound
  Preview:   Test body...
  → Saved to matter_communications (matter 08067)
```

Reply to that email from your Outlook account — the reply will be captured as `outbound` and linked to the same matter via `conversationId`, even without the subject tag.

### Step 10 — Renew Subscriptions

Subscription lifetimes ([docs](https://learn.microsoft.com/en-us/graph/change-notifications-overview#subscription-lifetime)):

- **Standard subscriptions** — up to 10,080 minutes (7 days)
- **Rich notification subscriptions** — up to 1,440 minutes (1 day)

Renew before they expire:

```bash
npm run renew
```

---

## Rich Notifications Flow (Steps 6R–10R)

This flow delivers email fields encrypted inside the notification itself — no secondary `GET /me/messages/{id}` call.

### Step 6R — Generate Encryption Keys

```bash
npm run gen-keys
```

This generates three files in the project root:

- `private_key.pem` — kept on your server, used to decrypt notifications
- `public_cert.pem` — sent to MS Graph during subscription creation
- `public_cert_base64.txt` — base64-encoded cert, read automatically by `subscribe-rich`

These files are gitignored and must never be committed.

### Step 7R — Expose Local Server with ngrok

In a new terminal (keep the standard ngrok running if using both flows):

```bash
ngrok http 3002
```

Copy the `https://` URL and add to `.env`:

```
WEBHOOK_RICH_URL=https://xyz789.ngrok.io/webhook-rich
```

### Step 8R — Start the Rich Webhook Server

```bash
npm run dev-rich
```

### Step 9R — Create the Rich Subscriptions

```bash
npm run subscribe-rich
```

This creates subscriptions with `includeResourceData: true` and selects `subject`, `from`, `bodyPreview`, `conversationId`, and `receivedDateTime` to be embedded in each notification.

### Step 10R — Test It

Send the same test email as Step 9. The rich webhook server terminal should print the same output, but no Graph API call was made to fetch the email — the data came directly from the notification payload.

---

## Managing Subscriptions

Delete all active subscriptions before recreating them to avoid duplicates:

```bash
npm run delete-subscriptions

# Then recreate whichever you need:
npm run subscribe
npm run subscribe-rich
```

---

## Project Structure

```
src/
  auth.ts                  — exchange refresh token for access token
  oauthServer.ts           — one-time OAuth flow to get a refresh token
  db.ts                    — PostgreSQL connection pool
  migrate.ts               — create matter_communications table and indexes
  communications.ts        — save and query matter_communications records
  fetchEmail.ts            — fetch email by message ID; extract matter ID; infer direction
  index.ts                 — standard webhook server (port 3001)
  subscribe.ts             — create standard webhook subscriptions
  indexRich.ts             — rich notification webhook server (port 3002)
  subscribeRich.ts         — create rich webhook subscriptions (with encryption)
  decryptNotification.ts   — decrypt encrypted resource data from MS Graph
  subscriptionStore.ts     — read/write subscription IDs to subscriptions.json
  deleteSubscriptions.ts   — delete all active subscriptions
  renew.ts                 — renew all subscriptions from subscriptions.json
```

---

## Scripts

| Command | Description |
|---|---|
| `npm run oauth` | One-time OAuth flow to get a refresh token |
| `npm run migrate` | Create the matter_communications table (run once) |
| `npm run dev` | Start the standard webhook server (port 3001) |
| `npm run subscribe` | Create standard subscriptions on inbox, junk, and sent items |
| `npm run renew` | Manually renew all subscriptions from subscriptions.json |
| `npm run dev-rich` | Start the rich notification webhook server (port 3002) |
| `npm run subscribe-rich` | Create rich subscriptions (requires `gen-keys` first) |
| `npm run gen-keys` | Generate RSA key pair for rich notification decryption |
| `npm run delete-subscriptions` | Delete all active subscriptions |
