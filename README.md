# Kaasu

**A spend tracker that lives in WhatsApp.** Every payment from your bank account pings you — and the people you share money with — the moment it happens, with today's running total by category. Reply with one word to categorise it. No app to install, no dashboard to remember to open.

```
💸 ₹620 · Corner Cafe
🍔 Food & dining · 13:05 · IDFC · Ravi

Today ₹2,340
👥 Ravi ₹1,440 · Asha ₹900
🛒 Groceries          900
🍔 Food & dining      620
💳 Subscriptions      499
🚗 Transport          321
```

Built for one household in a weekend, on a single Google Sheet and Apps Script. Zero servers, zero cost on Meta's test number.

## Why

Tracking apps show you charts after the month is over. The moment that changes behaviour is the moment the money leaves — and it changes most when someone else sees it too. Kaasu is an accountability loop, not a report.

## What it does

- **Instant alerts** for every debit (UPI, debit card) to everyone in the household, labelled with who spent it
- **One-word categorisation** by replying to an alert — the bot learns the payee for next time
- **Totals on demand**: `today`, `week` (Sunday-start), `month`, `yesterday`, `last week`, `summary`
- **Line items**: `details`, `details food week`, `what did asha spend this month`
- **Charts** (monospace bars, right in WhatsApp): `chart` by category, `chart week`, `chart daily` (last 14 days), `chart who`, `chart food`
- **Fixed vs variable**: month views and the digest show `🔒 Fixed ₹x (42%) · 🎯 Variable ₹y`. Fixed = bills, subscriptions, staff by default (Categories tab, column E); `fixed kids` / `variable kids` to change
- **Manual & back-dated entries**: `450 coffee`, `yesterday 1311 food @ Corner Cafe for Asha`
- **Paste any bank SMS** into the chat and it's logged — the universal fallback that needs no phone setup
- **Rules**: `rule amazon now groceries` — teach it permanently; `delete` by replying to a wrong alert
- **9 pm digest**: today and this week by category, who spent what, month running total, what's still untagged
- **Refunds** net out automatically: a credit from a merchant you paid (or any SMS saying refund/reversal) is logged as negative spend in the same category; `refund 500 food @ zomato` by hand
- **Transfers and investments** shown separately as "moved, not spent", by recipient
- Fixed, editable category list with aliases and emoji (Categories tab); `add category Pets 🐶` from chat
- **Watchlist** (optional): name merchants or amount ranges in Config (`WATCH_MERCHANTS`, `WATCH_BANDS`) and those payments are flagged in red, with a running count for the month
- `repair` re-categorises everything against the current rules

## How it works

```
Bank SMS ──► iPhone Shortcut / Android forwarder / paste into WhatsApp
                 │  POST {text, source, who}
                 ▼
         Google Apps Script (Code.gs, deployed as a web app)
                 │  parse → categorise → append row
                 ▼
         Google Sheet  (Transactions · Rules · Categories · Config · Daily · Dashboard)
                 │
                 ▼
         WhatsApp Cloud API ──► every household phone
                 ▲
                 └── replies & commands come back through the same webhook
```

Parsers included: IDFC First, Axis, Kotak (UPI and card formats). Adding a bank is one regex in `parseSms`.

## Setup (≈1 hour, once)

1. **Sheet + script.** Create a blank Google Sheet, copy its ID. Open [script.google.com](https://script.google.com) → New project → paste `Code.gs`. Project Settings → Script properties → add `SHEET_ID` and `WA_TOKEN` (from step 3). Run `setup()` once (approve permissions). Tabs appear. Run `migrateSecrets()` → note the `WEBHOOK_SECRET` it prints.
2. **Deploy.** Deploy → New deployment → Web app → *Execute as me*, *Anyone* → copy the URL into Config → `WEBAPP_URL`. Everywhere you use the URL (Meta, Shortcuts), append `?k=<WEBHOOK_SECRET>`. **Every code change afterwards needs Deploy → Manage deployments → ✏️ → New version** — or set up [automatic deploys from GitHub](docs/deploy.md) once and never do it by hand again.
3. **WhatsApp.** Follow [docs/whatsapp-setup.md](docs/whatsapp-setup.md): Meta app, permanent token, `spend_alert` template, webhook, publish, subscribe the WABA to the app. Then, from the chat, `setup template <WABA ID>` creates the richer `kaasu_alert` template: a proper alert (payment, category, today/week/month, top categories) for anyone who hasn't messaged the bot in 24 h, with a *Got it* button that lets them reply (see the doc). `setup template` alone also works — the account ID is discovered from the token. Fill `WA_*` rows in Config. `WA_NAMES` maps phone numbers to names (`91XXXXXXXXXX=Me,91YYYYYYYYYY=Partner`).
4. **Capture.** Per phone, either:
   - iPhone: a Shortcut with one action — *Get Contents of URL* → `WEBAPP_URL`, POST, JSON `{text: Shortcut Input, source: "SMS", who: "Name"}` — triggered by an Automation *When I get a message containing "Kotak Bank"* (text match is more reliable than sender match), Run Immediately.
   - Android: any SMS-forwarder app posting the same JSON.
   - Or nothing: paste the SMS into the chat.
5. Type `intro` (admin number) to send everyone the guide; `help` shows it any time.

## Commands

| Say | Get |
|---|---|
| `today` · `week` · `month` · `yesterday` · `last week` · `summary` | Totals by category, with per-person split |
| `details` · `details food week` · `asha month` | Numbered line items |
| `chart` · `chart week` · `chart daily` · `chart who` · `chart food` | Bar charts |
| `fixed` · `fixed kids` · `variable kids` | Fixed vs variable split; move a category |
| *(reply to an alert)* `food` | Tag it, learn the payee |
| `tag starbucks food` | Tag the latest payment matching a name |
| `rule amazon now groceries` | Permanent rule, re-files past rows |
| `450 coffee @ Chai Kings` · `5 dec 200 cab` | Manual / back-dated entry (`for Name` to assign) |
| *(reply to an alert or your own entry)* `delete` | Remove it |
| `add category Pets 🐶` · `categories` | Manage categories |
| `help` · `intro` · `repair` | Guide · broadcast guide · re-categorise all |

## Security

What the threat model is: one Apps Script URL that anyone on the internet can POST to, a WhatsApp token that can send messages as you, and a Sheet full of your spending.

- **Shared secret on the endpoint.** Run `migrateSecrets()` once; it generates `WEBHOOK_SECRET`. Append `?k=<secret>` to the web app URL in Meta's callback URL and in every Shortcut. Requests without it get `forbidden`. Until it's set the endpoint is open — fine for a first test, not for daily use.
- **Secrets live in Script Properties, not the Sheet.** `WA_TOKEN`, `WEBHOOK_SECRET`, `WA_PIN`, `SHEET_ID`. `migrateSecrets()` moves any that were in Config and blanks the cells. Anyone who can *view* the Sheet would otherwise be able to send WhatsApp messages as your business.
- **Allowlisted senders.** Commands are only accepted from numbers in `WA_RECIPIENTS`; `repair` and `intro` only from the first (admin) number. Combined with the secret, a forged webhook payload is rejected before that check.
- **Least privilege.** The script asks only for Sheets + external requests. No Gmail, no Drive.
- **What's stored.** Payee names, amounts, dates, your WhatsApp message IDs. No account numbers, no OTPs (OTP messages are ignored), no card numbers. Keep the Sheet private — it is the database.
- **Token hygiene.** Use a Meta *system user* token scoped to `whatsapp_business_messaging` + `whatsapp_business_management` only. Rotate it if it has ever been pasted anywhere.
- **Not covered.** Apps Script cannot read request headers, so Meta's `X-Hub-Signature-256` can't be verified — the URL secret is the substitute. Apps Script has no rate limiting; a leaked URL+secret could spam your WhatsApp until you rotate the secret (one function call).

## Costs and limits

- Meta test number: free, max 5 recipients. A real number needs Business Verification; utility messages then cost ≈₹0.12 each outside a user's 24-hour reply window, free inside it. Design around keeping that window open (one reply a day).
- Apps Script comfortably handles a household; expect to outgrow it around 30–50 households.

## Roadmap

- [ ] Self-serve onboarding over WhatsApp (invite codes, one sheet per household)
- [ ] Android capture app (notification listener)
- [ ] Account Aggregator integration for automatic, bank-agnostic capture
- [ ] Budgets in conversation ("keep me to 5k this week")
- [ ] HDFC / ICICI / SBI parsers (stubs exist — send me an SMS)

## Licence

MIT. *Kaasu* (காசு) is Tamil for money.
