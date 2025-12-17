# Timesheet Automation Installation Guide

## Prerequisites
- Python 3.8 or newer
- (Windows) Recommended: Use a virtual environment (venv)

## Steps

1. **Clone or copy the project folder to your system.**

2. **Open a terminal in the project directory.**

3. **Create and activate a virtual environment (recommended):**
   ```powershell
   python -m venv .venv
   .venv\Scripts\activate
   ```

4. **Upgrade pip (optional but recommended):**
   ```powershell
   python -m pip install --upgrade pip
   ```

5. **Install dependencies:**
   ```powershell
   pip install -r requirements.txt
   ```

6. **Run the desktop app:**
   ```powershell
   python desktop_app.py
   ```

7. **(Optional) Run the Streamlit dashboard:**
   ```powershell
   streamlit run dashboard.py
   ```

## Configure Email App Passwords

The pipeline signs in directly to your mailbox, so regular login passwords will fail once multi-factor auth is enabled. Generate an *app password* for each provider and store it in the environment variables (`TS_EMAIL_USER`, `TS_EMAIL_PASS`).

### Gmail (Google Workspace or personal Gmail)
- Ensure 2-Step Verification is turned on for the mailbox.
- Visit https://myaccount.google.com/security and open **App passwords** (search for “App passwords” if you do not see it immediately).
- Choose **Mail** as the app and **Other (Custom name)** if you want to label it (e.g., `TimesheetAutomation`).
- Click **Generate** and copy the 16-character password shown. Paste it (without spaces) into `TS_EMAIL_PASS` in your `.env` or Windows environment variables.

### Outlook (Microsoft 365 / Outlook.com)
- Sign in to https://myaccount.microsoft.com/security and enable **Two-step verification** if it is not already active.
- In **Additional security options**, locate **App passwords** → **Create a new app password**.
- Copy the generated password and store it in `TS_EMAIL_PASS`. Keep the mailbox username (often `user@domain.com`) in `TS_EMAIL_USER`.
- If the **App passwords** link is missing, your organization may block legacy IMAP/SMTP access; contact the tenant admin to allow app passwords or create a dedicated mailbox with IMAP enabled.

## Build a Windows Executable (.exe)

1. Install PyInstaller in your virtual environment:
   ```powershell
   pip install pyinstaller
   ```

2. Build the executable:
   ```powershell
   pyinstaller --onefile --windowed desktop_app.py
   ```
   - The `.exe` will be created in the `dist` folder.
   - Use `--windowed` to avoid a console window (for GUI apps).

3. Distribute the `dist\desktop_app.exe` file. Users can run it without installing Python or dependencies.

4. If your app needs extra files (like config, logs, etc.), include them in a ZIP with the `.exe`.

## Notes
- If you see errors about missing packages, check that all dependencies are listed in `requirements.txt`.
- For Tkinter: It is included with standard Python on Windows. If you get errors, ensure your Python installation includes Tkinter.
- For custom modules (e.g., `strict_document_validator`), ensure they are present in your project folder or installable via pip.
- Always test the `.exe` on a clean Windows machine before distributing.
- For advanced packaging (icons, hidden imports), see the [PyInstaller documentation](https://pyinstaller.org/en/stable/).

## Desktop Shortcuts & Auto Run

### Create a Desktop Shortcut
1. Build or copy `desktop_app.exe` to its final folder (e.g., `C:\TimesheetAutomation\desktop_app.exe`).
2. Right-click the file and choose **Show more options → Create shortcut**, or drag it with the right mouse button to the desktop and select **Create shortcuts here**.
3. Optional: Right-click the shortcut → **Properties** to set an icon, working directory, or run-as-admin behavior.

### Launch Automatically at Logon
Pick one method depending on how “automatic” you want the start-up to be:

1. **Startup Folder (per-user)**
   - Press `Win + R`, type `shell:startup`, press Enter.
   - Paste the shortcut into that folder. Windows will launch the exe each time the user signs in.

2. **Task Scheduler (more control)**
   - Open Task Scheduler → **Create Task**.
   - On the **General** tab, select “Run whether user is logged on or not” if you need background mode.
   - On the **Triggers** tab, add a trigger “At log on” (or on a schedule).
   - On the **Actions** tab, set **Program/script** to the full path of `desktop_app.exe`.
   - Check **Start in** points to the folder that contains the exe so it can find registry/log files.

3. **Windows Service (advanced)**
   - Not recommended for GUI apps, but you can wrap the Python pipeline in a service using NSSM or similar tools if you ever transition to a headless server mode.

Remember that the app still depends on environment variables (IMAP, Box/Dropbox credentials). Ensure they are set globally (System Environment Variables, `.env` file read at startup, or a config dialog) before configuring auto-start.

## Troubleshooting
- If you encounter issues, check the terminal for error messages and ensure all steps are followed.
- For help, provide the error message and your OS/Python version.
