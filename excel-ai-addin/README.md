# Excel AI Assistant 🤖 — إضافة ذكاء اصطناعي داخل إكسيل

A personal, sideloadable Office JS task-pane add-in: a chat sidebar inside
Excel (like Claude in Excel) that reads and edits the open workbook.
Write in **Egyptian Arabic or English**. It uses **your own LLM API key** —
there is no backend and no subscription to anyone else.

شريط جانبي جوه إكسيل تكلمه بالعربي أو الإنجليزي فيقرأ الشيت ويعدّله:
يكتب قيم ومعادلات، ينسّق، يعمل جداول ورسوم بيانية، يرتب ويفلتر.
بيشتغل بمفتاح API بتاعك انت، من غير سيرفر وسيط.

## What it can do / يقدر يعمل إيه

Tools the AI can call: `read_range`, `write_range` (values + formulas),
`format_range` (bold/fill/number format/borders/autofit), `add_sheet`,
`create_table`, `add_chart`, `sort_range`, `auto_filter`, `clear_range`.
Every action is logged in the sidebar. A safety toggle (on by default)
asks before overwriting or clearing non-empty cells, and **Ctrl+Z** in
Excel undoes edits.

## What you need / محتاج إيه

1. **An API key** from one provider (see costs below).
2. **Free static hosting** for these files over HTTPS — GitHub Pages is
   enough (steps below). Office refuses non-HTTPS add-in URLs.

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

### 4) Add your API key

Open the sidebar → **⚙️ Settings**:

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

You pay the provider per use — no other fees. A typical request (workbook
context + a few tool calls) is a few thousand tokens:
`gpt-4o-mini` or DeepSeek ≈ fractions of a US cent to ~1¢ per request;
Claude Sonnet ≈ a few cents per request. Set a monthly spending cap in
your provider dashboard to be safe.

## Privacy / الخصوصية

- Your API key never leaves your machine except to your chosen provider.
- The active sheet's used-range values (capped at 50×20) and your request
  are sent to that provider so the AI can see the workbook. Don't use it
  on confidential workbooks unless that provider's terms are acceptable.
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
  `read_range` beyond that. Very large workbooks cost more tokens.
- Charts are basic (column/bar/line/pie/scatter, auto series). No pivot
  tables, no VBA/macros, no external data connections.
- The model must support **tool/function calling** — all models in the
  table above do.

## Files

```
manifest.xml            sideload manifest (edit the username first!)
taskpane.html/.js/.css  the sidebar app
index.html              landing page for GitHub Pages
assets/icon-*.png       ribbon icons
Demo_Maintenance_Log.xlsx  sample workbook + starter prompts
test/test.js            unit tests (node test/test.js)
```
