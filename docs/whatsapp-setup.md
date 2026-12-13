# WhatsApp setup — Meta Cloud API, free test number (~45 min, laptop)

Every alert goes to WhatsApp. Nothing to install on anyone's phone.

## A. Meta app (15 min)
1. developers.facebook.com → log in with Facebook → My Apps → **Create App** → type **Business** → name it "Kaasu" → create.
2. In the app dashboard → **Add product → WhatsApp → Set up**. Create or pick a Business portfolio when asked (your name is fine).
3. You land on **API Setup**. Note two things on that page:
   - **Phone number ID** (under the test number "From") → Config `WA_PHONE_ID`
   - **To**: click *Manage phone number list* → add every household member's number → each gets an OTP on WhatsApp → enter it. (Test number allows 5 recipients.)
   ✅ Click "Send message" on that page — the hello_world template arrives on both phones.

## B. Permanent token (10 min) — the temporary one on that page expires in 24h
1. business.facebook.com → Settings → **Users → System users** → Add → name "tracker", role Admin.
2. **Assign assets** → Apps → pick your app → Full control.
3. **Generate new token** → pick the app → expiry **Never** → permissions `whatsapp_business_messaging` and `whatsapp_business_management` → Generate → copy it → Apps Script **Project Settings → Script properties → `WA_TOKEN`** (not the Sheet).

## C. Template (5 min + approval, usually minutes)
1. WhatsApp Manager → **Message templates → Create** → Category **Utility** → name `spend_alert` → language English.
2. Body: `{{1}}` — just that. Add sample text when asked, e.g. `₹620 → Zomato · Today ₹1,840 · Food ₹620`. Submit.
3. Config: `WA_TEMPLATE` = `spend_alert`, `WA_LANG` = `en`, `WA_RECIPIENTS` = both numbers, e.g. `91XXXXXXXXXX,91YYYYYYYYYY`.
   ✅ Script → run `testWhatsApp` → "Spend tracker connected" arrives on WhatsApp. (Until the template is approved, the test fails with a template error — wait and rerun.)

## How it behaves
- WhatsApp only lets a business send free-form text to someone who has messaged it in the last 24 h. Inside that window alerts arrive as normal text with the monospace tables; outside it they go through a template.
- **Better template (`kaasu_update`, recommended).** Two lines of content plus a *Got it* button. Tapping the button counts as messaging the bot, which reopens that person's 24 h window, so their next alerts come back fully formatted. Create it from the chat: as the admin, send `setup template <WABA ID>` (the WhatsApp Business Account ID is on the API Setup page; or put it in Config as `WA_WABA_ID` and send `setup template`). Check with `template status`; once APPROVED (usually minutes) it is used automatically. Until then the one-line `spend_alert` is used.
- Cost: free on the test number. If you later move to a real number, about ₹0.145 per templated alert, free inside the 24 h window.
- Someone who never replies to the bot only ever sees template alerts; tapping *Got it* once a day, or sending `today`, keeps them on full alerts.

## If anything in Meta's UI looks different
The menus move but the four things you need don't: Phone number ID, verified recipients, a never-expiring token, an approved `{{1}}` utility template.

## D. Webhook (so replies reach the script) (10 min)
1. App dashboard → WhatsApp → **Configuration** → Webhook → Edit. Callback URL = your web app URL **with `?k=<WEBHOOK_SECRET>` appended** (see README → Security). Verify token = the value of Config `WA_VERIFY_TOKEN` (default `kaasu-verify`). Verify and save.
2. Webhook fields → subscribe to **messages**.
3. App settings → Basic → fill Privacy Policy URL (any published Google Doc works) and a category → Save. Then **Publish** the app (left sidebar) so inbound messages are delivered.
4. **Important, easy to miss:** the WhatsApp Business Account must be subscribed to *your* app, or Meta silently never forwards messages. Check with the token in hand:
   `GET https://graph.facebook.com/v21.0/<WABA_ID>/subscribed_apps` — if your app isn't listed, `POST` to the same URL once.
   ✅ Type `today` in the chat → the bot answers within seconds.
