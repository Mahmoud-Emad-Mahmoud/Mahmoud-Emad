# Excel AI Assistant 🤖 — إضافة ذكاء اصطناعي داخل إكسيل

A personal, sideloadable Office JS task-pane add-in: a chat sidebar inside
Excel (like Claude in Excel) that reads and edits the open workbook.
Write in **Egyptian Arabic or English**.

Two modes:

1. **Muse bridge (default, no API key)** — there is no direct Muse API,
   so requests relay through **your own Google Sheet + Apps Script**
   (`relay/Code.gs`): the pane posts the request and a workbook snapshot,
   a Muse cron job picks it up (polls every 2 minutes), answers with a
   reply + edit actions, and the pane executes them. Honest latency:
   **typically 1–3 minutes** per request. One-time setup in Egyptian
   Arabic: **[relay/DEPLOY_AR.md](relay/DEPLOY_AR.md)**.
2. **API key (optional, instant)** — the pane calls an LLM provider
   directly from the browser with your own key. No backend.

شريط جانبي جوه إكسيل تكلمه بالعربي أو الإنجليزي فيقرأ الشيت ويعدّله:
يكتب قيم ومعادلات، ينسّق، يعمل جداول ورسوم بيانية، يرتب ويفلتر.
الوضع الافتراضي **Muse bridge** من غير مفتاح API: الطلب بيعدي على شيت
جوجل بتاعك و Muse بيرد عليه في دقيقة لـ ٣ دقايق عادةً. ولو عاوز رد فوري،
فيه وضع اختياري بمفتاح API بتاعك.

## What it can do / يقدر يعمل إيه

Tools the AI can call: `read_range`, `write_range` (values + formulas),
`format_range` (bold/fill/number format/borders/autofit), `add_sheet`,
`create_table`, `add_chart`, `sort_range`, `auto_filter`, `clear_range`.
Every action is logged in the sidebar. A safety toggle (on by default)
asks before overwriting or clearing non-empty cells, and **Ctrl+Z** in
Excel undoes edits.

## What you need / محتاج إيه

1. **Free static hosting** for these files over HTTPS — GitHub Pages is
   enough (steps below). Office refuses non-HTTPS add-in URLs.
2. For the default **Muse bridge** mode: a Google account (for your
   relay Sheet) and the one-time setup in
   [relay/DEPLOY_AR.md](relay/DEPLOY_AR.md) — no API key, no extra cost.
   For the optional instant mode instead: **an API key** from one
   provider (see costs below).

## Install — step by step / التثبيت خطوة بخطوة

### 1) Host the files on GitHub Pages (free, ~5 minutes)

1. On GitHub, create a **public** repository named `excel-ai-addin`
   (or reuse your existing `Mahmoud-Emad` repo — then the URL path changes
   accordingly).
2. Upload **all files in this folder** to the repo root
   (`taskpane.html`, `taskpane.js`, `taskpane.css`, `index.html`,
   `manifest.xml`, `assets/`, …).
3. Repo **Settings → Pages → Build and deployment → Deploy from a branch →
   `main` / (root)** → Save. After a minute your site is live at
   `https://YOUR-GITHUB-USERNAME.github.io/excel-ai-addin/`.

### 2) Edit the manifest

Open `manifest.xml` and replace **every** `YOUR-GITHUB-USERNAME` with your
GitHub username. (If you hosted under a different repo/path, adjust the
whole base URL.) Keep this edited copy on your PC — it is the file you
upload to Excel; it does not need to be the hosted one.

### 3) Sideload into Excel

**Excel for Windows (Microsoft 365 / 2021+):**
`Insert → My Add-ins → Upload My Add-in → Browse…` → pick your edited
`manifest.xml` → Upload. An **AI Assistant → Open AI Chat** button appears
on the Home ribbon.

**Excel on the web (office.com):**
`Insert → Add-ins → Upload My Add-in` → pick `manifest.xml`.
(Note: some work/school tenants block sideloading — personal accounts work.)

### 4) Connect a mode

Open the sidebar → **⚙️ Settings**.

**Muse bridge (default, no API key):** follow
[relay/DEPLOY_AR.md](relay/DEPLOY_AR.md) once (create a Google Sheet,
paste `relay/Code.gs` into Extensions → Apps Script, set the `SECRET`
script property, Deploy → Web app as *Me* / access *Anyone*), then paste
the `/exec` relay URL + the same secret into Settings and Save. Give
Muse the same URL + secret in chat so it can run the 2-minute cron that
answers the queue. Expect **1–3 minutes** per reply; the pane shows
"Muse is working…" with an elapsed timer and waits up to 10 minutes.
Muse gets a workbook snapshot upfront (sheet names, active sheet,
used range capped at 50×20, selection); if it needs more it replies
`need_read` with `read_range` actions, the pane runs them and posts the
results back automatically (up to 5 rounds).

**API key (optional, instant):** switch Mode to "API key (direct)" and
fill in:

| Provider | Base URL | Suggested model | Key from |
|---|---|---|---|
| OpenAI | `https://api.openai.com/v1` | `gpt-4o-mini` | platform.openai.com |
| DeepSeek (cheap) | `https://api.deepseek.com/v1` | `deepseek-chat` | platform.deepseek.com |
| OpenRouter | `https://openrouter.ai/api/v1` | any tool-capable model | openrouter.ai |
| Anthropic (Claude) | — (built in) | `claude-sonnet-4-5` | console.anthropic.com |

Paste the key, pick the model, **Save**. The key is stored only in your
browser's `localStorage` on your machine and sent directly to the provider.

### 5) Try it

Open `Demo_Maintenance_Log.xlsx`, open the sidebar, and try the prompts on
its second sheet, e.g. «احسب إجمالي ساعات التوقف والتكلفة وحطهم تحت الجدول».

## Costs / التكلفة

**Muse bridge mode: free** (your Google account + your existing Muse),
at the price of 1–3 minute latency.

API-key mode: you pay the provider per use — no other fees. A typical request (workbook
context + a few tool calls) is a few thousand tokens:
`gpt-4o-mini` or DeepSeek ≈ fractions of a US cent to ~1¢ per request;
Claude Sonnet ≈ a few cents per request. Set a monthly spending cap in
your provider dashboard to be safe.

## Privacy / الخصوصية

- **Bridge mode:** each request + workbook snapshot (sheet names, active
  sheet, used range capped at 50×20, selection, short chat summary) is
  stored as a row in **your own Google Sheet** until you delete it. The
  relay web app is deployed with access "Anyone" (required for the pane
  and Muse to reach it without Google sign-in); the shared secret is the
  only gate — anyone with both the URL and the secret can submit jobs and
  read replies. Never commit the URL+secret to the public repo. Full
  notes in [relay/DEPLOY_AR.md](relay/DEPLOY_AR.md).
- **API-key mode:** your API key never leaves your machine except to your
  chosen provider. The active sheet's used-range values (capped at
  50×20) and your request are sent to that provider so the AI can see the
  workbook. Don't use it on confidential workbooks unless that provider's
  terms are acceptable.
- CORS: the pane calls the API directly from the browser. OpenAI and
  Anthropic allow this (Anthropic via the
  `anthropic-dangerous-direct-browser-access` header, already set).
  Some other providers block browser calls — if you get a network/CORS
  error, switch provider/base URL.

## Limitations / حدود النموذج الأولي

- Prototype: not tested inside real Excel by its builder (no Excel in the
  build environment) — JS syntax, manifest XML and tool-call parsing are
  unit-tested (`node test/test.js`); first real run may surface small
  Office JS quirks. Report any error text from the sidebar.
- Context is capped (50 rows × 20 cols of the active sheet); the AI can
  `read_range` beyond that (bridge mode: via automatic `need_read`
  rounds). Very large workbooks cost more tokens in API mode, and bridge
  snapshots are trimmed to fit a Google Sheets cell (50,000 chars).
- Bridge mode is only as alive as the Muse cron answering the queue —
  if replies stop, check the `queue` tab in the relay Sheet (stuck
  `pending` = cron down; stuck `processing` >15 min auto-requeues).
- Charts are basic (column/bar/line/pie/scatter, auto series). No pivot
  tables, no VBA/macros, no external data connections.
- API-key mode: the model must support **tool/function calling** — all
  models in the table above do. Bridge mode needs no model choice.

## Files

```
manifest.xml            sideload manifest (edit the username first!)
taskpane.html/.js/.css  the sidebar app (bridge + API-key modes)
relay/Code.gs           Google Apps Script relay (paste into your Sheet)
relay/DEPLOY_AR.md      one-time bridge setup, Egyptian Arabic
index.html              landing page for GitHub Pages
assets/icon-*.png       ribbon icons
Demo_Maintenance_Log.xlsx  sample workbook + starter prompts
test/test.js            unit tests (node test/test.js)
```
