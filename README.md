# CV Builder

Browser-based CV builder with **live preview**, **Word (.docx)** export, and **install-as-app (PWA)** support.  
Everything runs **in your browser** — no server, no accounts, no uploads of your data.

## Install as an app (PWA)

After you open the site over **HTTPS** (GitHub Pages) or `localhost`:

| Platform | How |
|----------|-----|
| **Chrome / Edge (desktop)** | Click **Install app** in the header, or the ⊕ install icon in the address bar |
| **Android Chrome** | **Install app** button, or menu → *Install app* / *Add to Home screen* |
| **iPhone / iPad (Safari)** | Share → **Add to Home Screen** (iOS does not show a custom install button) |

Once installed it opens full-screen (standalone), works offline for the UI shell, and keeps drafts in this device’s browser storage.

## New in v4.2 (Native-Grade Installable PWA)

- **Rich App-Store Install Sheet:** Added wide desktop (`1280×720`) and mobile (`540×960`) screenshots in `manifest.webmanifest` so Chrome, Edge, and Android show a rich visual install prompt.
- **OS File Association (`file_handlers`):** Double-click any exported CV `.json` / `.cvjson` backup on Windows, macOS, or ChromeOS to open it directly inside installed CV Builder.
- **App Icon Shortcuts (`shortcuts`) & Single-Window Focus (`launch_handler`):** Right-click the desktop icon or long-press the phone icon to jump directly to **Job Match**, **Cover Letter**, **My CVs**, or **Import**.
- **Android Share Target (`share_target`):** Share any job description from LinkedIn or Chrome directly to CV Builder to auto-score it in ATS Job Matcher.
- **Cross-Platform Install Guide + Persistent Storage + One-Click Updates:** Dedicated visual guide for iPhone/iPad Safari (`Share → Add to Home Screen`) & desktop browsers, `navigator.storage.persist()` draft protection, live Offline indicator badge, and instant Service Worker update banner.

## New in v4 Pro (Executive Output & Smart Workflows)

- **4 Visual Document Design Styles** (*Classic ATS*, *Executive Band*, *Harvard Academic*, *Swiss Minimal*) with live visual wireframe previews—rendered identically across Live Preview, PDF, HTML, and **Word (`.docx`)**.
- **Executive Typography:** Right-aligned dates on Education & Experience rows, selectable **Skills layout** (*Compact Inline*, *2-Column Grid*, *Classic Bullets*), and **side-by-side 2-column References** in both Preview and `.docx`.
- **Inline `**bold**` and `*italic*` Formatting:** Highlight numbers, tools, and KPIs inside bullets and summaries—rendered cleanly in HTML, PDF, and `.docx`.
- **Smart Import from CV / LinkedIn Text (`📥 Import text`):** Paste any old CV or LinkedIn text locally to auto-fill contact info, links, summary, skills, education, and experience.
- **Role-Specific Starter Packs** (*Agriculture & Research*, *Developer & Data*, *Corporate & Operations*, *Fresh Graduate*), **Entry ▲/▼ Reorder**, and **Live Word Count** density badge.

## New in v3 (Job-Ready Suite)

- **ATS Job Description Matcher (`🎯 Job Match`):** Paste any job post or scholarship call locally to get a live match score, matched vs. missing keyword breakdown, and 1-click **+ Add to Skills** injection.
- **Cover Letter & Application Email Companion (`✉ Cover Letter`):** Auto-drafts a tailored cover letter and short application email from your live CV, with **Word (.docx)**, **Print/PDF**, and 1-click Copy.
- **Professional Headline + Links + 3 Header Layouts:** Add a subtitle/headline, LinkedIn, and Portfolio/GitHub/ORCID links, and switch between *Classic Left*, *Compact Inline* (saves vertical space), and *Modern Centered* across Preview, PDF, and `.docx`.
- **Action Verbs & Impact Formula Bank (`⚡ Action verbs`)** + **One-Click Fit to 1 Page (`Fit 1p`)** + **Duplicate Entry (`⧉ Copy`)** + **Standalone `.html` CV export**.
- **Edge Security & Offline PWA v3:** Includes Cloudflare `_headers` (strict CSP, HSTS, Early Hints), `functions/_middleware.js` (anti-scraper/downloader), non-intrusive `shield.js`, and all-device responsive polish (320px phones to 4K monitors, iOS anti-zoom).

## New in v2

- **CV health** score with fix-it links (email, length, action verbs, measurable results, page count)
- **Section jump bar** + progress line in a sticky header
- **Undo / redo** (Alt+Z / Alt+Shift+Z), **My CVs** (several saved versions + auto-backup)
- **Dark mode**, accent colour presets, preview zoom, page-break guides, live page count
- **Copy as plain text** for online application forms
- Shortcuts: Ctrl/⌘+S save Word, Ctrl/⌘+P print
- Faster: Word library loads on demand, preview skips unchanged renders, stale-while-revalidate offline cache
- Mobile preview opens as a full-screen sheet

## What’s included

- Inline section headings (✎ or double-click)
- Drag-and-drop + ▲▼ reorder
- Auto-save draft (`localStorage`)
- Auto-collapse empty sections
- Templates: Fresher, Professional, Europass-style, Academic, Minimal ATS
- Skill proficiency levels
- Export / import JSON
- Self-hosted `docx` library (offline Word generation after cache)
- Photo crop + resize presets
- Keyboard focus rings, reduced-motion support
- Responsive layout (sticky actions on mobile, safe-area insets)
- **PWA**: manifest, service worker, icons, install prompt

## What is *not* built (possible later)

These are common extras **not** in this version — say if you want any:

- Multi-column / creative visual templates  
- Cloud sync across devices  
- Real AI writing (current suggestions are rule-based)  
- LinkedIn import  
- Cover-letter companion  
- Multiple saved profiles in one browser  
- Collaboration / share link  

## Local run

```bash
npx serve .
# or
python3 -m http.server 8080
```

Open the printed URL (prefer a local server over `file://`).

## Deploy to GitHub Pages

```bash
git init
git add index.html styles.css app.js enhance.js sw.js manifest.webmanifest \
  lib/ icons/ README.md .gitignore
git commit -m "CV Builder PWA"
git branch -M main
git remote add origin https://github.com/YOUR_USER/cv-builder.git
git push -u origin main
```

**Settings → Pages → Deploy from branch → `main` / root**  
Site: `https://YOUR_USER.github.io/cv-builder/`

PWA install requires HTTPS (Pages provides that).

## Layout

```
.
├── index.html
├── styles.css
├── app.js
├── enhance.js            # v2 features
├── sw.js                 # service worker
├── manifest.webmanifest
├── icons/                # 192, 512, apple-touch, favicon
├── lib/docx.umd.js
├── README.md
└── .gitignore
```

## Privacy

No analytics backend. Drafts stay in `localStorage` on your device.  
Photos/signatures only appear in files **you** download.

## Credits

Md. Habib Hasan Himel — CV Builder.  
`docx`: [dolanmiu/docx](https://github.com/dolanmiu/docx). Not affiliated with Europass / EU.
