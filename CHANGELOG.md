# Changelog

All notable changes to the **AD-BS Converter** Excel Add-in are documented here.  
Version numbers match the `<Version>` tag inside `manifest.xml`.

---

## [1.0.0.3] — 2027-01-01
### Changed
- **Manifest Metadata & URLs:** Updated `manifest.xml` to set `ProviderName` to `Anuj Lamsal`, relabeled ribbon group/button strings to **AD-BS Converter**, and pointed `SupportUrl` and `LearnMoreUrl` to `https://github.com/anujlamsal/ad-bs-converter`.
- **Branch & Deployment Split:** Moved compiled GitHub Pages output (`dist/`) to the `gh-pages` branch while keeping full source code (`src/`, `assets/`, `manifest.xml`, and build config) on `main`.

### Fixed
- **AD/BS Header Handling:** Fixed header row handling during date conversion.
- **Repo Hygiene:** Added `.gitignore` exclusions for `node_modules/` and `.vscode/`.

---

## [1.0.0.2] — 2027-01-01
### Fixed
- **Excel Ribbon Icon Rendering:** Re-validated `manifest.xml` with `office-addin-manifest` to clear XML resolution issues that caused a broken-image placeholder in Excel Web.
- **Cache Busting:** Bumped `<Version>` in `manifest.xml` to force Excel to drop stale cached icons and load the live GitHub Pages assets.
- **Asset Directory Cleanup:** Removed placeholder `.gitkeep` file from `assets/` after confirming all PNG icons deployed cleanly.

### Added
- **Documentation:** Added `README.md` with sideloading instructions for individual users, Microsoft 365 IT admin deployment steps, and troubleshooting tips.
- **Version History:** Added `CHANGELOG.md` to track manifest updates and releases.

---

## [1.0.0.1] — 2026-12-31
### Changed
- **Production URLs:** Updated all `<IconUrl>`, `<HighResolutionIconUrl>`, `<SupportUrl>`, `<SourceLocation>`, `<AppDomain>`, and `<bt:Url>` / `<bt:Image>` references in `manifest.xml` from `localhost` to GitHub Pages (`https://anujlamsal.github.io/ad-bs-converter/`).
- **Custom Branding:** Cropped and resized the custom calendar logo into required Office Add-in icon dimensions (`16x16`, `32x32`, `64x64`, `80x80`, and `128x128`) and synced them across `assets/` and `dist/assets/`.

### Fixed
- **GitHub Pages Deployment:** Switched live hosting to the `ad-bs-converter` repository on GitHub Pages with verified HTTPS asset delivery.

---

## [1.0.0.0] — 2026-12
### Added
- **Initial Release:** Built the Excel Office.js web add-in (`AD-BS Converter`) using React and `nepali-date-converter`.
- **Core Functionality:** Converts selected spreadsheet cells bidirectionally between Gregorian (AD) and Bikram Sambat (BS) dates from the Excel task pane.
- **Manifest Setup:** Configured initial `manifest.xml` for local sideloading and ribbon integration.
