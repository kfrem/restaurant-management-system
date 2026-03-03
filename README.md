# Restaurant Management System

A complete restaurant ordering and management system. Customers order online, staff manage everything from a PIN-protected dashboard — no database required.

## Features

- 🍽️ **Customer landing page** — hero, menu, How It Works section
- 🛒 **Online ordering** — Dine-In, Collection (with date/time), Delivery (with zones & charges)
- 📱 **Mobile-first** — works perfectly on phones, tablets and desktops
- 📋 **Management dashboard** — live order tracking, menu editor, reports, settings
- ⚙️ **Full settings** — change restaurant name, currency, VAT, delivery zones, PIN
- 📊 **Reports** — charts, CSV export
- 📖 **Built-in user guide** — printable as PDF
- 🔐 **PIN-protected staff access** — subtle staff login link in footer
- 💾 **No database needed** — stores data in JSON files on the server

## Quick Deploy (Hostinger / cPanel / any PHP host)

1. Upload `hostinger_upload.zip` to your subdomain folder
2. Extract the ZIP — you'll have `index.html` + `api.php`
3. Visit your URL — the system is live!
4. Click **Staff Login** in the footer → enter PIN **1234**
5. Go to **Settings** → update your restaurant name, PIN, menu etc.

## Files

| File | Description |
|------|-------------|
| `online_version/index.html` | Main web app (customer + management) |
| `online_version/api.php` | PHP REST API — handles all data |
| `online_version/HOW_TO_DEPLOY.txt` | Detailed deployment guide |
| `online_version/PRINT_AS_PDF.html` | Printable seller/client guide |
| `hostinger_upload.zip` | Ready-to-upload ZIP (index.html + api.php) |
| `restaurant_system.html` | Standalone offline version (localStorage) |
| `build_enhanced_excel.py` | Python script to generate Excel version |

## Default Credentials

- **Management PIN:** `1234` ← change this immediately in Settings

## Requirements

- Any PHP hosting (Hostinger, GoDaddy, SiteGround, etc.)
- PHP 7.0+
- No MySQL / database needed
