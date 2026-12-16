# www.umycs.com

Static website built with [Astro](https://astro.build) and hosted on Netlify.

- `npm run dev`: local preview at http://localhost:4321
- `npm run build`: refreshes product data from SeaTable (when a token is set) and builds to `dist/`

## Product data

Products come from the PDM base in SeaTable (table `Portfolio`, active rows only).
At build time `scripts/fetch-portfolio.mjs` reads them with a **read-only** base API token
from the Netlify environment variable `SEATABLE_API_TOKEN`. Without a token, or if SeaTable
is unreachable, the committed snapshot `src/data/portfolio.raw.json` is used.

`src/lib/products.js` hides internal rows (industries starting with "Sample list"),
template placeholder text and supplier references in the allergen notes.

Only Portfolio data is ever published. Financial/Pricing views, Supplier, Production,
COA and PSL data must never be read by the website.
