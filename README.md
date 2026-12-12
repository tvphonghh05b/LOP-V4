# Maritime LOP & NOR Manager (Windows Desktop Software)

Offline Windows desktop application bundling all **68 standardized maritime Letters of Protest (LOP), Notice of Readiness (NOR), Letters of Indemnity (LOI), Sea Protests, and Bunkering Protests** (`Maritime_LOP_Blank_Forms_68_Final-v16.docx`).

## Features
- **68 Shipboard Forms in 5 Operational Groups** (Pre-Cargo, During Cargo, Post-Cargo, At Sea, Bunkering) with instant English/Vietnamese search.
- **Ship Particulars Profile:** Enter Vessel Name, IMO, Flag, Call Sign, Master Name, Voyage, Port, Cargo, Charter Party Date, and optional Ship's Stamp PNG once — auto-fills across all 68 forms and saves permanently in `%APPDATA%\MaritimeLOPManager`.
- **Interactive Controls:** Calendar Date Picker (`dd/MMM/yy`), `HH:MM` Time Selector (`Now LT` / `Now UTC`), Arrival Location, optional Lat/Long Position, Loading/Discharging, Quantity Basis (`approx.` / `B/L quantity`), Charter Party Date Option, Tender Method, clickable checkboxes, and editable data tables.
- **1-Click Export:** Export any single form cleanly to **Microsoft Word (`.docx`)** or **PDF (`.pdf`)** (uses MS Word COM if installed on Windows, or built-in offline ReportLab engine automatically).
- **Saved Voyage Drafts:** Save, reload, and manage completed LOPs/NORs by Voyage & Port.

---

## How to Build `.exe` & Windows Setup Installer on GitHub (No Local Python Needed)

### Step 1: Create a GitHub Repository
1. Sign in to GitHub and click **New repository** (e.g. `Maritime-LOP-Manager`, Private or Public).
2. Unzip `Maritime_LOP_Manager_GitHub_Build.zip` on your computer.

### Step 2: Upload Files to GitHub
- **Option A (GitHub Web UI):** Open your new repo -> click **uploading an existing file** -> drag & drop ALL files and folders inside the extracted folder (make sure `.github/workflows/build-windows.yml` is included!) -> click **Commit changes**.
  - *Tip:* If Windows Explorer hides `.github` or if GitHub Web UI skips dotfiles on drag-and-drop, use Git CLI (Option B) or create `.github/workflows/build-windows.yml` via **Add file -> Create new file** in GitHub.
- **Option B (Git CLI — Recommended):**
  ```bash
  git init
  git add .
  git commit -m "Initial commit: Maritime LOP & NOR Manager v1.0"
  git branch -M main
  git remote add origin https://github.com/<YOUR_USERNAME>/<YOUR_REPO>.git
  git push -u origin main
  ```

### Step 3: Download Your Windows `.exe` Files
1. Go to the **Actions** tab of your GitHub repository.
2. Click the running workflow **Build Windows EXE & Setup Installer** (usually takes ~3-5 minutes).
3. Scroll down to **Artifacts** and download:
   - **`Maritime-LOP-Manager-Windows-Setup-EXE`** -> contains `Maritime_LOP_Manager_Setup_v1.0.exe` (standard Windows Setup installer with Desktop & Start Menu shortcuts + Uninstaller).
   - **`Maritime-LOP-Manager-Portable-EXE`** -> contains `Maritime_LOP_Manager_Portable.exe` (single-file portable `.exe`, no installation needed).

*(Optional: Push a tag like `git tag v1.0.0 && git push origin v1.0.0` to automatically publish both `.exe` files under GitHub **Releases**.)*
