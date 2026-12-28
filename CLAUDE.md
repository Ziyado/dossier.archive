# Dossier Archives: notes for Claude

This repository is the website at https://dossierarchives.com, served by GitHub Pages from `main`.
Dossier collects and preserves Egyptian graphic design ephemera and the information around each piece.

Changes reach the public site only when the owner merges a pull request. Work on a branch, open a
pull request as a proposal, and never push to `main` or merge.

## How the site is built

- The whole site is one file, `index.html`: HTML, CSS and JavaScript together. No build step, no
  framework, no package manager. Keep it that way.
- Data comes from the owner's Google Sheet through an Apps Script web app. The URL is
  `const DATA_URL` near the top of the script. **Never change `DATA_URL`.**
- `const SAMPLE` holds embedded sample records. They're used only when the feed can't be read.
  Don't edit them unless the issue is about sample data.
- `apps-script/Code.gs` is a copy of the script that runs inside Google Sheets. Editing it here
  changes nothing until the owner pastes it into Apps Script and redeploys a **New version**. If a
  proposal changes it, say so under "Things to check".
- Routes are hash-based: `#cabinet` (home), `#index`, `#about`, `#contact`, `#drawer-<slug>`,
  `#work-<id>`, `#designer-<id>`, `#entity-<id>`, `#movement-…`, `#style-…`, `#typo-…`, `#kind-…`.
- `CNAME`, `.nojekyll`, `fonts/` and `assets/` belong to the hosting setup. Leave them alone unless
  the issue asks.

## Design system (keep to it)

- **Category colours:** Practical Ephemera `#FF72D8`, Promotional Collateral `#FF7C13`,
  Media Marketing Collateral `#EBFF5A`, Social and Commemorative Ephemera `#008FE6`.
  Subcategories get saturated variations of their category's colour, set by `shades()` in the script.
- **Type:**
  - Josephine Sans Bold, loaded as Josefin Sans, `--f-display`: H1 and category names.
  - Gotham Book, with Montserrat as fallback, `--f-struct`: H2, H3 and IDs.
  - Europa Light, with Mulish as fallback, `--f-edit`: H4, H5, B1 and B2.
  - Use these CSS variables, not new font families.
- **The idea:** a filing cabinet: drawers, staggered guide tabs, papers, lined paper, sticky notes,
  and binders for the page navigation. New UI should feel like part of that world.
- **Logo:** the ملف wordmark is a CSS mask (`.logo`) recoloured to the text colour.

## Rules for changes

- Keep each change to what the issue asks. Don't restyle unrelated parts.
- Values from the sheet are text: escape them with `esc()` before they go into HTML.
- It must work at 390 px wide (phone), at about 720 px, and on desktop, with no sideways scrolling.
- Keep keyboard access working: visible focus, buttons as `<button>`, links as `<a>`.
- Images and fonts must come from the page itself, Google Fonts, or the sheet's Drive links. No
  other hosts.

## Checking your work

- After editing, extract the script and run a syntax check:
  `node -e "const s=require('fs').readFileSync('index.html','utf8');const m=[...s.matchAll(/<script>([\s\S]*?)<\/script>/g)].map(x=>x[1]).join('\n');new Function(m);console.log('ok')"`
- Read your diff (`git diff`) before committing, and make sure nothing outside the request changed.
- If the issue includes a mockup image, compare your change against it and list any differences
  under "Things to check" in the pull request.
