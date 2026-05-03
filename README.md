# Thoughtrons PowerPoint Add-in — V1.5

A Microsoft 365 PowerPoint add-in that adds a **Thoughtrons** ribbon tab with a 32-layout slide library, classification banners, and quick-insert buttons for the most-used slides.

```
PowerPoint ribbon
└── Thoughtrons
    ├── Slide Library    ┊  [Big button] — opens a side pane with all 32 layouts as a thumbnail picker
    ├── Quick Insert     ┊  Cover · Section · Two Column · Stats Grid · Closing  (one click each)
    └── Classification   ┊  UNCLASSIFIED · INTERNAL · RESTRICTED · CONFIDENTIAL
```

**The slide library has 32 layouts across 7 categories:**

- **Open** (5) — Cover, Cover with hero, Agenda, Section divider, Sub-section
- **Tell** (6) — Big statement, Two column, Three pillars, 2×2 quadrant, Image-led hero, Quote
- **Show** (6) — Stats grid, Single big number, Comparison, Before/after, Spec sheet, Customer logos
- **Plan** (5) — Roadmap, Process steps, Phase gates, Maturity model, System architecture
- **People** (3) — Team grid, Single bio, Stakeholder map
- **Manage** (3) — Project status (RAG), Risks & mitigations, Action items
- **Close** (4) — Q&A, Next steps, Contact, Thank you

Plus 4 classification banners (UNCLASSIFIED / INTERNAL / RESTRICTED / CONFIDENTIAL).

The folder structure is designed so the design team can add new layouts without touching ribbon configuration — drop a new layout into `build_slides.js`, run two scripts, and it appears in the library automatically.

---

## What's in this folder

```
addin/
├── manifest.xml              ← Office tells PowerPoint about the add-in via this file
├── README.md                 ← this document
├── build_slides.js           ← builds the 11 slide-template fragments from code
├── encode_slides.py          ← encodes those fragments into src/slides.js (base64)
│
├── slides_src/               ← per-layout .pptx fragments (one slide each)
│   ├── cover.pptx
│   ├── section_divider.pptx
│   └── …
│
├── src/                      ← the add-in's runtime
│   ├── commands.html         ← function-file (loads Office.js + slides.js + commands.js)
│   ├── commands.js           ← ribbon button handlers
│   ├── slides.js             ← AUTO-GENERATED — base64 slide payloads
│   ├── taskpane.html         ← brand-guide pane that opens via the Help button
│   └── (no taskpane.js — taskpane is static for now)
│
└── assets/icons/             ← ribbon icons at 16, 32, 80 px (required by Office)
    ├── tab-{16,32,80}.png
    ├── slide-{16,32,80}.png
    ├── classify-{16,32,80}.png
    └── guide-{16,32,80}.png
```

---

## ONE-TIME DEPLOYMENT (for the IT admin)

There are three steps. Budget 60-90 minutes the first time.

### Step 1 — Host the files at an HTTPS URL

Office add-ins require all manifest URLs to be HTTPS. Pick **one** of these hosting options:

#### Option A · GitHub Pages (recommended for V1, free, takes ~10 minutes)

1. Create a new private GitHub repo, e.g. `thoughtrons/powerpoint-addin`.
2. Push the contents of this `addin/` folder to the repo root.
3. In **Settings → Pages**, set Source to "Deploy from a branch", branch `main`, folder `/` (root). Save.
4. GitHub will publish at `https://thoughtrons.github.io/powerpoint-addin/` within a few minutes.
5. Verify by visiting `https://thoughtrons.github.io/powerpoint-addin/src/commands.html` — it should load (white page is correct).

#### Option B · SharePoint (keeps everything inside the M365 tenant)

1. In SharePoint, create a new document library named e.g. `Brand Toolbox / PowerPoint Addin`.
2. Upload the `addin/` folder contents preserving the structure (`src/` and `assets/icons/` subfolders).
3. Get the public web URL of each file. SharePoint URLs are long; you'll find-replace the base URL in `manifest.xml`.

#### Option C · Azure Static Web Apps (also free for low traffic)

1. Create a Static Web App resource in Azure, point it at the GitHub repo, no build step needed.
2. Note the deployed URL.

### Step 2 — Update the base URL in the manifest

Open `manifest.xml` and **find/replace**:

```
https://thoughtrons.github.io/powerpoint-addin
```

with whichever HTTPS URL Step 1 gave you (no trailing slash). The placeholder appears 13 times — all need to change.

### Step 3 — Deploy to the organisation via Microsoft 365 admin center

1. As a Global or Office Apps admin, go to <https://admin.microsoft.com> → **Settings → Integrated apps → Upload custom apps**.
2. Choose **Office Add-in**, then upload the `manifest.xml`.
3. Assign to **Entire organization** (or a specific group/users for piloting).
4. Save. Within ~6-24 hours, the **Thoughtrons** tab appears in PowerPoint for every assigned user, on Windows, Mac, and PowerPoint on the web.

> **For piloting before org-wide rollout:** Each user can sideload the add-in for themselves. In PowerPoint: **Home → Add-ins → Get add-ins → MY ADD-INS → Upload My Add-in** and select `manifest.xml`. The tab appears immediately for that user only.

---

## Verifying it works

After deployment, open PowerPoint → look for the **Thoughtrons** tab next to Home/Insert/Design. Click any "Insert Slide" button → a Thoughtrons-branded slide should appear after the current selection. Click **Brand Guide** → the design system pane opens on the right.

If nothing happens or the tab doesn't appear:

- Confirm all manifest URLs return 200 OK in a browser (`https://yourhost/manifest.xml`, the icons, `commands.html`, `taskpane.html`).
- Confirm the manifest validates in the [Office Add-in Validator](https://devblogs.microsoft.com/microsoft365dev/office-add-in-manifest-validation/).
- In PowerPoint, **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs** — the hosting URL may need to be added on Windows.
- Sometimes the tenant takes up to 24 hours to propagate. Restart PowerPoint after a few hours.

---

## EXTENDING THE ADD-IN (for the design team)

The system is designed to grow. Here's how to do common changes.

### Add a new layout to the slide library

This is the most common change. Adding a layout to the library is **3 steps and never touches the ribbon**:

1. **Build the slide.** Open `build_slides.js`. Add a new entry to `LAYOUTS`:
   ```js
   ["Tell", "My new layout", "my_new_layout", (s) => {
     // your slide construction code, using same C / F design tokens
   }],
   ```
   The first three fields are: category (must be one of Open / Tell / Show / Plan / People / Manage / Close / Classification), display name, and a unique key (snake_case, used as the file name).

2. **Regenerate.** From the `addin/` folder:
   ```bash
   node build_slides.js          # builds slides_src/my_new_layout.pptx + thumbnails
   python3 encode_slides.py      # bundles into src/slides.js
   ```

3. **Add it to the taskpane manifest.** Open `src/taskpane.html` and add a row to the `LAYOUTS` array (it mirrors `src/layouts.json` which `build_slides.js` writes — just copy the line for your new layout from there).

That's it. The new layout appears in the slide library taskpane the next time anyone opens it.

(Re-deploy the changed files to your host afterwards, and bump the manifest `<Version>` so PowerPoint refreshes the cache.)

### Promote a library layout to a ribbon Quick-Insert button

Only do this for the 1-2 most-used layouts in any given quarter — the ribbon should stay focused.

1. In `manifest.xml`, copy any existing `<Control xsi:type="Button">` block in `GroupQuick`, change the `id`, label string, and `<FunctionName>` to e.g. `insertQuote`.
2. In `src/commands.js`, add: `Office.actions.associate("insertQuote", handlerFor("quote"));`
3. In `manifest.xml`, add the label/tip strings (`<bt:String id="Btn.Quote.Label">` and `Btn.Quote.Tip`).
4. Re-deploy and bump version.

### Tweak the brand colours or fonts

`build_slides.js` and `src/taskpane.html` both contain a `C` / `--accent` colour token block. Change the values, regenerate the slides, redeploy. Keep them in sync between the two files (the brand guide pane reflects the design system).

### Update the brand guide content

Edit `src/taskpane.html`. No regeneration needed — just push to the host and the next time anyone opens the pane it picks up the new content.

### Change the ribbon tab name / icon

In `manifest.xml`, edit `<bt:String id="ThoughtronsTab.Label">` for the name. Replace the four `tab-{16,32,80}.png` files in `assets/icons/` for the icon.

### Add a new classification level

1. Add a `classify_<name>` entry to `LAYOUTS` in `build_slides.js`, regenerate.
2. Add an `<Item>` block inside `<Items>` in the Classification menu (manifest).
3. Wire `Office.actions.associate("insertClassify<Name>", handlerFor("classify_<name>"))` in commands.js.
4. Re-deploy.

---

## Known limitations of V1

- **Slide insertion replaces the slide layout.** The inserted slide brings its own master with it. If a user has applied a different theme to their deck, our slide will still look right but their existing slides won't match. This is by design — every Thoughtrons slide stands on its own design system.
- **Classification banners are inserted as a full slide.** V2 should overlay banners on the *current* slide via a shape-insert API rather than a slide-insert. The PowerPoint JS API supports this — see `slide.shapes.addGeometricShape` — so it's a small extension.
- **The taskpane is static.** No interactivity beyond reading the brand guide. V2 could let users pick variants (e.g., "Stats Grid 2×2" vs "Stats Grid 1×4") from the pane.
- **Fonts.** The slides specify Helvetica Neue / Helvetica / Consolas. If the user's machine doesn't have these (uncommon on Mac, occasional on Windows), Office substitutes an alternative. To enforce typography, embed the fonts via the master template's font theme — a follow-up task.

---

## V2 roadmap (suggested)

In rough priority order:

1. Convert classification banners to *overlay-on-current-slide* (no longer inserts a placeholder slide).
2. Add a "validate slide" button that checks the active slide for off-brand colours/fonts and flags violations in the taskpane.
3. Add a "Stamp footer" button that auto-fills programme name / date / classification on every slide.
4. Add an "Insert team bio" button with a picker for which team member.
5. Add a "Library" tab in the taskpane for one-off insertable elements (logos, signature blocks, partner logos).
6. Telemetry — log which buttons get used so the design team knows what to invest in for V3.

---

## Maintainers

- **Brand owner:** Anirudh Srivastava (anirudh@thoughtrons.in)
- **Design team:** owns the slide layouts, brand guide content, and taskpane copy.
- **IT admin:** owns the M365 deployment, hosting URL, and version bumps in the manifest.

When in doubt about whether a change is allowed: keep the design system rules in `Thoughtrons_Brand_Guide.docx` as the source of truth.
