# AUPA Alumni Network - Cloudflare Pages Deployment & PWA Installation Guide

This package provides a **production-ready static web build** for the **AUPA Alumni Network** (Anna University Physics Association, Department of Physics, College of Engineering Guindy - CEG, Anna University, Chennai; Patron: Prof. Dr. R. Asokamani).

---

## 📁 Deployment Package Overview

The web deployment folder is located at:
```
cloudflare-deployment/
```
*(An identical copy is also provided in `dist/` and as a ready-to-upload zip archive `cloudflare-deployment.zip`)*

### Structure of `cloudflare-deployment/`:
- `index.html`: Main responsive portal markup with PWA meta tags & install triggers
- `style.css`: Complete styling system, glassmorphic UI, responsive layouts, and PWA banners
- `app.js`: Alumni directory logic, batch chronicler, local storage synchronization, Excel/CSV exporter
- `pwa.js`: PWA install prompt orchestrator (Chrome Desktop, Android, iOS Safari, and offline monitor)
- `sw.js`: Service worker handling offline caching, cache-first static assets, and instant updates
- `manifest.webmanifest` & `manifest.json`: Web App Manifest with app metadata, shortcuts & icons
- `_headers`: Cloudflare Pages HTTP header rules (Zero-cache for SW/manifest, long-term asset cache, security headers)
- `_redirects`: Cloudflare Pages routing & SPA fallback configuration
- `icons/`: High-resolution icons (72x72, 96x96, 128x128, 144x144, 152x152, 180x180, 192x192, 384x384, 512x512, maskable icons, apple-touch-icon, and SVG vectors)

---

## 🚀 3 Ways to Deploy on Cloudflare Pages

### Option 1: Direct Upload via Web Dashboard (Recommended & Fastest — 30 Seconds)
1. Go to the [Cloudflare Dashboard](https://dash.cloudflare.com/) and sign in.
2. In the left navigation, click **Workers & Pages**.
3. Click **Create Application** > choose the **Pages** tab.
4. Click **Upload assets**.
5. Set your Project Name (e.g., `aupa-alumni` or `aupa-physics-ceg`).
6. Drag and drop the **`cloudflare-deployment`** folder (or drag and drop **`cloudflare-deployment.zip`** directly).
7. Click **Deploy site**.
8. Your site goes live instantly with free automatic HTTPS/SSL at:
   ```
   https://aupa-alumni.pages.dev
   ```

---

### Option 2: Deploy via Cloudflare Wrangler CLI (Command Line)
If you have Node.js / Wrangler installed, deploy with a single terminal command:
```bash
npx wrangler pages deploy cloudflare-deployment --project-name=aupa-alumni
```
*(On first run, Wrangler will open your browser to authorize your Cloudflare account, then upload and deploy within seconds).*

---

### Option 3: Connect via GitHub / GitLab (Continuous Deployment)
1. Push your repository to GitHub or GitLab.
2. In Cloudflare Dashboard > **Workers & Pages** > **Create application** > **Pages** > **Connect to Git**.
3. Select your repository.
4. In the build settings:
   - **Framework preset**: `None`
   - **Build command**: *(leave blank)*
   - **Build output directory**: `cloudflare-deployment`
5. Click **Save and Deploy**. Any future Git commit will automatically build and publish to your Cloudflare Pages domain.

---

## 🌐 Custom Domain Setup (Optional)
To attach a custom domain (such as `alumni.aupa-ceg.org` or `aupa.org`):
1. In Cloudflare Pages, open your `aupa-alumni` project.
2. Select the **Custom domains** tab.
3. Click **Set up a custom domain** and enter your domain name.
4. Cloudflare will automatically provision SSL certificates and route traffic with zero downtime.

---

## 📱 How "Install as App" Works

### 1. Google Chrome & Edge on Desktop (Windows, macOS, Linux)
- **Omnibox Icon**: An install icon (`⊕` or `⬇`) appears on the right side of the URL address bar.
- **In-Page Navbar Button**: Clicking the golden **"Install App"** button in the navigation bar triggers the official Chrome desktop install prompt.
- **Experience**: The app opens in its own dedicated, clean window without browser address bars, tabs, or clutter. It adds an icon to your Windows Start Menu, Desktop, and taskbar.

### 2. Android Mobile (Chrome, Edge, Samsung Internet)
- **Automatic Smart Banner**: A floating card titled *"Install AUPA Alumni App"* appears at the bottom with one-tap *"Install App Now"*.
- **Navbar Button**: Tapping the top navbar **"Install App"** button triggers the native Android WebAPK installation.
- **Experience**: The app installs as a native Android application with its own launcher icon, splash screen, and full-screen display.

### 3. Apple iOS & iPadOS (Safari)
- Safari does not support automated prompt events. When an iPhone or iPad user taps **"Install App"**, the app presents a clean, graphical instruction card:
  1. Tap the **Share** button `⎋` in Safari's bottom toolbar.
  2. Scroll down and tap **"Add to Home Screen"** `⊕`.
  3. Tap **"Add"** in the top right corner.
- **Experience**: The AUPA atom icon appears on the iOS home screen and launches in fullscreen standalone mode (no Safari URL bars).

### 4. Offline & Cache Resiliency
- The Service Worker (`sw.js`) automatically pre-caches all essential web shell assets.
- If an alumnus loses internet connectivity or travels abroad, the portal will continue to load instantly.
- When offline, a top alert badge informs the user: *"Offline Mode Active • Running seamlessly from local storage & cached records"*.
- Registrations submitted offline are stored in `localStorage` and can be synced or exported to Excel/CSV anytime.

---

## 🔄 Instant Multi-User Bidirectional Google Sheets Sync Setup

The portal at `https://aupa-alumni.pages.dev` features real-time bidirectional synchronization with `AUPA_Database` in Google Sheets under `My Drive > VIRA > Apps > Databases > Alumni > AUPA` (ID: `1bQeQ7T3X-yzQTv4P03aIcnlE88Vb2cedaLcfV0ZE8Go`).

### How It Works Across Multiple Users:
1. **Zero Configuration for End Users**:
   - When any user visits `https://aupa-alumni.pages.dev`, their browser automatically reads `Patron_&_Portal_Overview` via Google Sheets GViz.
   - It discovers the published Apps Script Web App URL and enables two-way push without requiring manual setup on individual phones or computers.
2. **Instant Inbound Sync (Google Sheets ➔ Web Portal)**:
   - Polling runs automatically every 5 seconds and whenever the browser tab gains focus.
   - Any edits made directly in Google Sheets (alumni directory, feedbacks, chat, tributes, contact email) appear on the live portal within seconds.
3. **Instant Outbound Sync (Web Portal ➔ Google Sheets)**:
   - Any action taken by any user on `https://aupa-alumni.pages.dev` (new registration, profile edit, memory tribute, discussion feedback, threaded reply, upvote, or chat message) is instantly pushed to the Google Apps Script Web App via dual transport (CORS-friendly POST + JSONP fallback).
   - The Apps Script writes the data directly into the appropriate Google Sheets tab (`Alumni_Directory`, `Feedbacks`, `Chat`, `Memories_&_Tributes`, `Mobile_Auth_Registry`, `Daily_Log`).
   - If an update is made while offline or during intermittent connectivity, it is queued safely in `localStorage` and flushed automatically as soon as connection is restored.

### Activating the Apps Script Web App in Google Sheets (One-Time Setup):
1. In Google Sheets `AUPA_Database`, open **Extensions > Apps Script**.
2. Paste the full contents of `AUPA_Database_Google_Sheets_Refresh_Macro.js` and click **Save** (disk icon).
3. Click **Deploy > New deployment**.
4. Select type **Web app**.
   - **Description**: `AUPA Bidirectional Live Sync`
   - **Execute as**: `Me (your Google account)`
   - **Who has access**: `Anyone` *(Crucial: allows web visitors to write without needing a Google sign-in prompt)*
5. Click **Deploy** and authorize permissions when prompted.
6. Once deployed:
   - Click the custom Google Sheets menu: **"🔄 AUPA Tools" > "🔗 View / Copy Web App Live Sync URL"**.
   - It will automatically save the URL into row 16 of `Patron_&_Portal_Overview`.
   - From that moment onward, every user on `https://aupa-alumni.pages.dev` will automatically connect to this Web App!
   - Alternatively, open **Super Admin Console (Password: `vira`)** on `https://aupa-alumni.pages.dev`, paste the Web App URL into the **Google Apps Script Web App URL** input, and click **"Save & Connect Webhook"**. This immediately broadcasts the URL to Google Sheets for all global users!
