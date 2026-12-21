🇬🇧 **English** | 🇹🇷 [Türkçe](README.tr.md)

# Beslenme & Antrenman Takip (Offline-First PWA)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![PWA](https://img.shields.io/badge/PWA-Offline--First-5A0FC8?logo=pwa&logoColor=white)](https://horaciahidir.github.io/beslenme-takip-pwa/)
[![OCR](https://img.shields.io/badge/OCR-Tesseract.js%20v5-3776AB)](https://github.com/naptha/tesseract.js)
[![Sync](https://img.shields.io/badge/Sync-Google%20Sheets%20%2F%20Apps%20Script-34A853?logo=googlesheets&logoColor=white)](Code.gs)
[![Live Demo](https://img.shields.io/badge/Live%20Demo-GitHub%20Pages-FF6B1A)](https://horaciahidir.github.io/beslenme-takip-pwa/)

A mobile-first, dark-themed **Progressive Web App (PWA)** for daily nutrition, workout, and macro tracking with offline support, client-side **Tesseract.js v5** screenshot OCR (for Huawei Health), CSV export, and two-way **Google Sheets** logging via Google Apps Script.

🌐 **Live Demo:** [horaciahidir.github.io/beslenme-takip-pwa](https://horaciahidir.github.io/beslenme-takip-pwa/)

---

## Architecture

```mermaid
flowchart LR
    UI["Mobile-First Dark PWA (index.html / app.js)"] --> SW["Service Worker (sw.js — Offline Cache)"]
    UI --> Local["localStorage + Offline Sync Queue"]
    UI --> OCR["Client-Side OCR (Tesseract.js v5 — Huawei Health Screenshots)"]
    Local <-->|"POST add / delete (ID + fallback)"| GAS["Google Apps Script (Code.gs)"]
    GAS <--> Sheet["Google Sheets Log"]
```

---

## Key Features

- **Offline-First PWA (`sw.js` + `manifest.json`):** Installable on Android/iOS home screens with local caching for core assets and automatic offline queueing (`localStorage`) when disconnected.
- **Fast Meal & Workout Logging:**
  - **One-Tap Preset Menu:** Add frequent meals instantly from a bottom-sheet picker.
  - **Manual / KYK Meal Entry:** Flexible form for cafeteria or custom meals with calories, protein, carbs, fat, and notes.
  - **Workout Logger + Client-Side OCR:** Upload a Huawei Health workout screenshot directly inside the app — `Tesseract.js v5` parses workout metrics in the browser with no backend server required.
- **Daily Macro & Energy Targets:** Tracks calories against configurable BMR (`baseMetabolism`), daily baseline activity (`dailyActivityBase`), active sport burn, and daily protein targets.
- **Undo & Reliable Sync:** Features a **3.5-second undo toast** after changes and syncs additions/deletions to Google Sheets by unique row `ID` (with display-value fallback matching for legacy rows without an `ID`).
- **CSV Export:** Export your logged nutrition and workout history directly as CSV.
- **Zero Build Step:** Pure vanilla HTML, CSS, and JavaScript — host directly on GitHub Pages with `.nojekyll`.

---

## Setup Your Own Google Sheets Backend

1. Create a new Google Sheet and open **Extensions → Apps Script**.
2. Paste the contents of [`Code.gs`](Code.gs) and save.
3. Click **Deploy → New deployment → Type: Web app** (`Execute as: Me`), deploy it, and copy the resulting Web App URL.
4. Open the PWA **Settings** screen, paste **your own** Web App URL, and save.

> **Security Tip:** If you fork or host your own instance publicly, consider adding a shared secret token check inside `Code.gs` and avoid committing your personal live Web App URL into public source code.

---

## Project Structure

```text
beslenme-takip-pwa/
├── index.html       # Mobile-first UI layout & bottom-sheet modals
├── styles.css       # Dark-theme responsive styling
├── app.js           # Logging logic, macro calculations, OCR & offline sync queue
├── Code.gs          # Google Apps Script backend for Google Sheets add/delete sync
├── sw.js            # Service Worker for offline asset caching
├── manifest.json    # Web App Manifest (standalone portrait PWA)
├── icons/           # 192×192, 512×512 PNG & SVG app icons
└── .nojekyll        # Direct static serving on GitHub Pages
```

---

## Author

**Ahmet Hıdır** — Mechanical Engineering Student · Automotive, HPDC & Engineering AI Automation  
[Portfolio (`mrhidir.com.tr`)](https://mrhidir.com.tr) · [LinkedIn](https://www.linkedin.com/in/ahmet-hidir-1266a7262) · [GitHub (`@HoraciaHidir`)](https://github.com/HoraciaHidir)

## License

Licensed under the [MIT License](LICENSE).
