
# Stackable

**How much bitcoin can you actually stack this month?**

Most budgeting apps tell you what you spent. This one tells you what your debt is costing you in bitcoin you would otherwise be stacking.

Your card's interest rate is an abstraction. 21% means little. But "this card costs you 27,518 sats a month" — and "clearing it frees 388,493 sats a month" — is a tradeoff you can actually feel. Stackable prices every one of your debts in sats, next to the interest, so you can see what each one is quietly taking from your stack.

It answers the question you actually have: after rent, after the card payments, after the groceries — how much is genuinely left to put into bitcoin this month? And it answers it in sats.

One Google Sheet. One script. No account, no subscription, no company holding your data. Free.

<p align="center">
  <img src="assets/screenshot-summary.png" alt="Stackable summary screen showing how much is stackable this month" width="260">
  <img src="assets/screenshot-debts.png" alt="Debts screen showing what debt costs per month in sats" width="260">
  <img src="assets/screenshot-expenses.png" alt="Expenses list" width="260">
</p>

---

## What it does

- **Log an expense in seconds.** Photograph a receipt, or type three fields.
- **See your stackable figure** in dollars and in sats, recalculated the moment you spend.
- **See what your debt costs you** — in interest per month, and in sats — and what paying it down faster would actually change.
- **Your data stays in a spreadsheet you own.** Open it, read it, edit it, export it, delete it.

## What it doesn't do

- No account, no sign-up beyond your Google account.
- No bank connection. You photograph or type; it records.
- No telemetry, no analytics, no tracking.
- **No investment advice.** It prices the choice. It does not tell you what to buy.

---

## Install (about 2 minutes)

**Setup needs a computer or tablet.** It's a two-minute job on desktop; after that you use Stackable entirely on your phone, as a home-screen app. Everything is free, and you need one Google account.

### 1. Copy the template

Click **[this template link](https://docs.google.com/spreadsheets/d/1Ley7W2KndzjpqPas9rAYi6wec3hnukpeb-KfDFtV9fQ/copy)** and answer **Make a copy**.

You get a private Sheet in your own Drive with the app already inside it. Timezone, permissions and the web-app defaults are already configured — there is nothing to paste.

### 2. Deploy the web app

In your copied Sheet:

1. **Extensions → Apps Script**
2. **Deploy → New deployment**
3. Click the gear icon next to "Select type" → **Web app**
4. **Execute as:** **Me**
5. **Who has access:** **Only myself**
6. **Deploy**, then authorise when Google asks

Google will warn you the app isn't verified. That's expected — it's your own script, not someone else's:

> **Advanced** → **Go to Stackable (unsafe)**

It will ask for permission to access your spreadsheets and Google Drive. That's how it reads your ledger.

It also needs to call external APIs — bitcoin price, exchange rates, and Gemini when you scan a receipt.

### Why "Only myself" matters

A web app set to **Anyone** runs as you, reading your sheet, for anyone who has the URL. A shared link would be a shared bank statement. Keep it on **Only myself**. If you ever change it for testing, change it back.

### 3. Move it to your phone

Copy the `/exec` URL from the deployment:

```
https://script.google.com/macros/s/AKfycb.../exec
```

Open it on your **computer** first. Because the screen is wide, Stackable shows an **"Open Stackable on your phone"** panel with a QR code:

- **Scan it with your phone camera.** Open the link in **Safari** on iPhone or **Chrome** on Android, signed into the same Google account.
- Then **Share → Add to Home Screen** (iPhone) or **Menu → Add to home screen** (Android).

No QR scanner? Tap **Copy link** and send the URL to yourself.

### 4. Fill in your numbers

Settings asks for five things:

- **Salary, take-home** — what actually lands in your account, after tax and deductions
- **Partner / other income**
- **Fixed monthly costs** — rent or mortgage, car payment, childcare or tuition, utilities, internet, phone, insurance
- **Monthly spending target** — leave it at 0 and the app works it out from your own history once two complete months exist
- **Currency** — defaults to USD

Until you fill these in, the app shows "Spent this month" instead of a stackable figure. That's not a bug; it has nothing to calculate from yet.

**The loan rule, in one place.** Fixed costs is a living-costs bucket — a mortgage or car payment belongs there, whole. The one exception is **credit card payments**: those go in **Debts**, because that's where the interest gets priced. Enter a card payment in both places and your stackable figure drops twice.

---

## Optional: receipt scanning

Scanning is the one feature that needs an API key. **The app works fully without it** — you just type expenses instead of photographing them. Typing takes about twenty seconds; a photo takes three.

To turn it on:

1. Go to **[aistudio.google.com](https://aistudio.google.com)**, signed in with the same Google account
2. **Get API key** → **Create API key**
3. Copy it. No spaces, no line breaks
4. In Stackable: **Settings → Receipt scanning**, paste, Save

Keys come in two shapes — older ones start `AIza...`, newer ones `AQ.Ab...`. Both work.

**Honest caveat:** Google has been tightening the free tier. Some new accounts are asked to enable billing on a Cloud project before a key works, even inside the free allowance. If Google asks you for a card, that's between you and Google. A few receipts a day should cost nothing, but I can't promise your account won't be asked.

---

## Using it

### The stackable figure

Income, minus fixed costs, minus your card payments, minus what you've spent, minus what the rest of the month will cost at your current pace.

Every term comes from something you entered or something you actually spent. Nothing is a placeholder, and nothing is optimistic. Spend more today and the number moves today.

### Logging an expense

Tap **+**. Photograph the receipt — the app reads vendor, amount, date and category and shows you a draft to check before saving — or type it.

<p align="center">
  <img src="assets/screenshot-add-expense.png" alt="Adding an expense: photograph a receipt or type it" width="270">
</p>

Green entries are money coming back (Reimbursed). They reduce what the month cost, rather than counting as spending.

### Categories

The app files every expense into one of these. Use these exact names if you're pasting rows into the sheet:

`Groceries & Household` · `Eating Out` · `Transport` · `Health` · `Fun` · `Kids` · `Gifts` · `Sats` · `One-off` · `Reimbursed`

- **Sats** — bitcoin you bought. Doesn't count as spending; it's the point.
- **One-off** — a repair, a holiday booking. Real money, but not a daily rate, so it's tracked separately from your pace.
- **Reimbursed** — money someone paid you back. Enter as a negative amount.

Older names like `groceries` still fold into `Groceries & Household`, so old history never orphans itself.

### Debts

<p align="center">
  <img src="assets/screenshot-debts.png" alt="Debt overview: what the debt costs per month, in sats and dollars" width="270">
  <img src="assets/screenshot-debt-detail.png" alt="One card: payoff date, and what paying more would change" width="270">
</p>

Each card shows **facts**: balance, rate, what you pay, when it clears at that payment.

The card at the top shows the **decision**: what the debt costs you in interest every month, and what clearing it would free up.

The **If I paid** chips show what a higher payment actually changes — months saved, interest saved. If a chip shows no earlier month, no higher payment buys you one; it still saves interest, and the line says so.

### Your data

**Settings → Open my spreadsheet** takes you to the Sheet.

Tabs: **Expenses**, **Settings**, **Debts**, **DebtHistory**, **DebtPayments**.

Deleting the app does not delete your data. Deleting the spreadsheet does.

---

## Use it as a spreadsheet

This is the part most people miss, and it's why the ledger is a plain table instead of a black box.

The **Expenses** tab has fixed columns and a stable id per row:

```
date | vendor | amount | currency | category | payment | photo | confidence | logged_at | id | updated_at
```

That means you can **paste a bank CSV straight into the sheet** and the app picks it up immediately. Summary, pace, by-category and the budget suggestion all recompute — including months from before you installed anything.

Three things make pasted data behave:

- **Blank currency means your ledger currency.** Leave it empty and the row counts as whatever is in Settings. Put in a different code (`EUR` on a trip) and it converts at the live rate before it touches any total.
- **Old category names fold silently.** `groceries` becomes `Groceries & Household`.
- **Columns are matched by position.** Paste in the same order and the app treats those rows as real expenses.

Useful for: backfilling three months from your bank export so the target calculation has something to work with on day one; bulk-adding a holiday's receipts; fixing a mistyped category across fifty rows at once.

Same caveat as any spreadsheet: a wrong date files a row in the wrong month, and text in `amount` gets skipped rather than guessed at.

---

## Troubleshooting

**The app won't load**
Check **Deploy → Manage deployments**. It must say **Execute as: Me** and **Who has access: Only myself**, and you must be signed into that same Google account. The URL only works for you.

**I changed the code and nothing happened**
Edit the existing deployment and choose **New version**. Creating a new deployment makes a new URL and you'd have to re-add it to your home screen.

**Scanning says a Gemini key is needed**
Settings → Receipt scanning, paste it, Save. Typing an expense never needs a key.

**Scanning fails with 403 or 404**
The model name is retired or wrong. Clear the Gemini model field — the app then uses its built-in default, which is what most people want.

**An expense is missing**
Check its date in the sheet. Wrong year, wrong month. The list shows one month at a time; use the arrows beside the month name.

**Summary and Expenses disagree**
They shouldn't — both convert foreign rows at the same rate. If they differ, one row has an unrecognised currency code. Check the `currency` column for a typo.

**Photos scan slowly**
Free-tier Gemini can take 20–40 seconds on a cold start. Better light, closer framing. Or just type it.

---

## What it costs

- Apps Script: free
- Google Sheets: free
- Bitcoin price and exchange rates: free public APIs
- Gemini: free tier, roughly 20 receipts a day
- **Total: nothing**, unless Google asks you to enable billing on your own account

---

## Privacy, plainly

Your spreadsheet is yours. The only outbound requests are bitcoin price and exchange-rate lookups, plus Google's Gemini API when you scan a receipt. The setup QR code is an image generated by a public QR service, which sees only your app's deployment URL — never your data. No analytics, no telemetry, no copy of your data anywhere but your own Drive.

Everyone who uses Stackable deploys their own copy, with their own sheet and their own URL. Nobody shares an instance. Nobody can reach anyone else's data.

---

## Feedback

This is a v1, written by one person and released free. If something is broken, confusing, or missing, tell me. Open an issue in this repo — there are also links at the bottom of Settings inside the app.

---

## Support

Stackable is free, and stays free. There is no paid tier, no trial, no upsell.

If it saved you money and you want to say thanks, you can send sats over Lightning:

**`roguishwhip83@walletofsatoshi.com`**

<img src="assets/donate-qr.png" alt="Lightning address QR code" width="200">

No account, no card, no amount suggestions — whatever you feel like, or nothing at all. It goes towards the time this took and keeping it maintained.

---

## Licence

Do what you like with it. Copy it, change it, share it.
