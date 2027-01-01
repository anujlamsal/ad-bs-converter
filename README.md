# AD-BS Converter (Excel Add-in)

An Excel Add-in for converting dates between **AD (Gregorian)** and **BS (Bikram Sambat)** directly inside Microsoft Excel.

* **Live Hosting:** `https://anujlamsal.github.io/ad-bs-converter/`
* **Manifest File:** `manifest.xml` (available in the repository root)
* **Platform:** Microsoft Excel (Web & Desktop)

---

## Quick Start: How to Install (Sideloading)

Since this add-in is distributed directly via its manifest file, you can load it into Excel in under a minute.

### Step 1: Download the Manifest

1. Open the repository on GitHub: `https://github.com/anujlamsal/ad-bs-converter`
2. Click on **`manifest.xml`**.
3. Click the **Download raw file** icon (or save the page as `manifest.xml`) to your computer.

### Step 2: Upload to Excel

**On Excel for the Web:**

1. Open any workbook in Excel Web.
2. Go to the **Home** tab → click **Add-ins** → select **More Add-ins**.
3. Open the **MY ADD-INS** tab.
4. Click **Upload My Add-in**, browse to the downloaded `manifest.xml`, and click **Upload**.

**On Excel for Windows / Mac (Desktop):**

1. Open Excel and go to **Insert** → **Get Add-ins** (or **Home** → **Add-ins**).
2. Click **MY ADD-INS** → **Upload My Add-in** (if available in your ribbon).
3. Select the downloaded `manifest.xml` and confirm.

Once uploaded, the **AD-BS Converter** calendar icon will appear on your **Home** ribbon.

---

## Organization-Wide Deployment (For IT Admins)

If you want to deploy **AD-BS Converter** to all employees in a company or firm using Microsoft 365 without publishing to the public Microsoft Marketplace:

1. Sign in to the **Microsoft 365 admin center**.
2. Navigate to **Settings** → **Integrated apps**.
3. Click **Upload custom apps**.
4. Choose **Excel** as the app type and select **Upload manifest file (.xml)**.
5. Upload `manifest.xml` from this repository.
6. Assign the add-in to specific users, groups, or the entire organization and click **Deploy**.

The add-in will automatically appear in assigned users' Excel ribbons.

---

## Project Structure & Hosting

The add-in is statically hosted on **GitHub Pages** from the root of this repository:

| Path | Description |
| :--- | :--- |
| `manifest.xml` | Office Add-in manifest pointing to GitHub Pages URLs and icon assets |
| `taskpane.html` / `taskpane.js` | Main task pane UI and conversion logic |
| `commands.html` / `commands.js` | Ribbon command handlers |
| `assets/` | Add-in icon suite (`icon-16.png`, `icon-32.png`, `icon-64.png`, `icon-80.png`, `icon-128.png`, `logo-filled.png`) |

All URLs in `manifest.xml` point to `https://anujlamsal.github.io/ad-bs-converter/`.

---

## Troubleshooting

* **Broken or missing icon on the ribbon:** Ensure Excel has cleared its cache. Remove the add-in under **Manage My Add-ins**, bump the `<Version>` tag inside `manifest.xml` if you made changes, and re-upload it.
* **Manifest validation fails:** Run the official Office Add-in validator locally before uploading:

  ```powershell
  npx office-addin-manifest validate dist\manifest.xml
  ```
* **Icon URLs returning 404:** Verify that GitHub Pages is active and that the `assets/` folder contains the exact lowercase filenames (`icon-16.png`, `icon-32.png`, `icon-64.png`, `icon-80.png`).

---

## Local Development & Updating

When updating the add-in or icons locally:

1. Rebuild your project so `dist/` is up to date.
2. Bump `<Version>` in `dist\manifest.xml` (e.g., `1.0.0.1` → `1.0.0.2`).
3. Validate the manifest:

   ```powershell
   npx office-addin-manifest validate dist\manifest.xml
   ```
4. Upload the updated files (`dist/` contents and `dist/assets/`) to the root of the GitHub repository so GitHub Pages redeploys.
5. Re-upload the updated `manifest.xml` in Excel to pick up the latest version.

---

## Support & Issues

For questions, bug reports, or updates, open an issue in the GitHub repository:\
`https://github.com/anujlamsal/ad-bs-converter/issues`