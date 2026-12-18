# ShopGoodwill Misc, Optics & Knives Scanner (`113`, `447`, `379`)

Automated, **read-only** ShopGoodwill arbitrage scanner covering:
- **Miscellaneous** (`categoryId: 113`)
- **Binoculars & Optics** (`categoryId: 447`)
- **Pocket Knives** (`categoryId: 379`)

Never places bids or buys anything.

## Quick GitHub Setup (Browser UI Only)
1. Create a new **private** GitHub repository named `"shopgoodwill-misc-scanner"`.
2. Click **"Add file"** → **"Upload files"**, and upload `"scanner.py"`, `"misc_config.json"`, `"requirements.txt"`, and `"README.md"`. Commit them.
3. Because browsers often skip hidden `.github` folders, click **"Add file"** → **"Create new file"**.
4. In the filename box, type `".github/workflows/misc_scan.yml"` and paste the contents of the standalone `misc_scan.yml` file. Commit it.
5. *(Optional, free)* To pull live eBay active-listing comps, go to **Settings** → **Secrets and variables** → **Actions** → **New repository secret** and add `"EBAY_CLIENT_ID"` and `"EBAY_CLIENT_SECRET"`. Without them, the scanner falls back to `misc_config.json` benchmarks at \$0 cost.
6. Open the **Actions** tab → click **"ShopGoodwill Misc, Optics & Knives Scanner"** → **"Run workflow"** to test immediately, then download `ShopGoodwill_Misc_Digest_*.xlsx` from the **Artifacts** section.
