# Install Stackable

**Setup needs a computer or tablet.** It is a 2-minute job on desktop. After that you use
Stackable entirely on your phone, as a home-screen app.

## 1. Copy the template — 30 seconds

Click **[this template link](https://docs.google.com/spreadsheets/d/1Ley7W2KndzjpqPas9rAYi6wec3hnukpeb-KfDFtV9fQ/copy)**
and answer **Make a copy**.

You now have a private Sheet in your own Drive with the app already inside it. The
manifest, timezone, permissions and web-app defaults are already configured — there is
nothing to paste.

## 2. Deploy the web app — 1 minute

In your copied Sheet:

1. **Extensions → Apps Script**
2. **Deploy → New deployment**
3. Click the gear next to "Select type" → **Web app**
4. **Execute as:** **Me**
5. **Who has access:** **Only myself**
6. **Deploy**, then authorise when Google asks

> **Why "Only myself"?** The app runs as you, on your account, reading your sheet.
> Choosing "Anyone" would let anyone holding the URL open your app and see your figures.

Google will warn the app is not verified. It is your own script:

> Click **Advanced** → **Go to Stackable (unsafe)**

The script asks for three permissions: your spreadsheets, your Drive, and the ability to
call external APIs (bitcoin price and the Gemini receipt reader).

7. Copy the `/exec` URL, which looks like
   `https://script.google.com/macros/s/AKfycb.../exec`

## 3. Move it to your phone — 20 seconds

Open the `/exec` URL on your **computer** first. On a wide screen Stackable shows an
**"Open Stackable on your phone"** panel with a QR code.

1. Scan the QR with your phone camera, and open it in **Safari** (iPhone) or **Chrome**
   (Android), signed into the same Google account.
2. Then: **iPhone** Share → **Add to Home Screen**; **Android** Menu → **Add to home screen**.

No scanner? Tap **Copy link** and send the URL to yourself.

## 4. Connect — 1 minute

The app asks for a **Gemini API key** to read receipt photos.

- Get one: [aistudio.google.com](https://aistudio.google.com) → **Get API key** → **Create API key**
- Scanning only. **You can skip it** and still log expenses by typing.

Your data goes into the Sheet you copied. You do not need to create one or paste any IDs.
Then fill in your numbers in Settings. Done.

---

## Something went wrong

The [README troubleshooting section](README.md#troubleshooting) covers the five things that
actually break: missing key, wrong model property, deployment access, missing expense
(wrong year), and slow photo scans.

The single most common one: **"Who has access" set to "Anyone"**. That means anyone
holding your URL can open your app and see your figures. Change it back to **Only myself**.

---

## Updating to a new version

1. Copy the new code over the old code in the editor
2. Save
3. **Deploy → Manage deployments →** pencil icon on the existing deployment
   **→ Version: New version → Deploy**

Do **not** create a new deployment — that gives you a new URL and you would have to
re-add it to your home screen.

---

## Alternative: manual setup from `Code.gs`

Use this if you would rather not copy the template, or you want the script completely
standalone. Steps 4 onwards are the same.

### 1. Create the script

1. Open **[script.new](https://script.new)** — a blank Apps Script project
2. Rename it to `Stackable` (top left, where it says "Untitled project")
3. Select everything in the editor and delete it
4. Paste the **entire** contents of [`Code.gs`](Code.gs)
5. Press **Save**

### 2. Paste the manifest

1. Left sidebar: gear icon → **Project Settings**
2. Tick **"Show `appsscript.json` manifest file in editor"**
3. Back in **Editor**, open `appsscript.json`
4. Replace everything with the contents of [`appsscript.json`](appsscript.json)
5. Save

> If you skip this step the app still runs, but it will default to a different timezone
> and lose the declared scopes and web-app defaults.

### 3. Deploy

Continue from **step 2** above.
