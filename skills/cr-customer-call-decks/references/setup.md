# One-time setup (per teammate, about 5 minutes)

Works on **macOS** and **Windows**. The decks are ~25 MB, above the 10 MB the Google Drive connector can download, so the skill works through **Google Drive for desktop** on your computer.

1. **Google Drive for desktop** installed and signed in with your Seven Senders account (drive.google.com/drive/downloads).
2. **Parcel Help Desk shortcut in My Drive.** In Google Drive in the browser, find the folder *Parcel Help Desk*, right-click › Organise › *Add shortcut* › My Drive. After a minute it shows under My Drive › Parcel Help Desk:
   - Mac: in Finder under Google Drive › My Drive;
   - Windows: in File Explorer on the Google Drive drive (usually `G:`) › My Drive.
   If the doctor can't find it (another drive letter or folder), set `CCD_PARCEL_HELP_DESK` to the full path of the Parcel Help Desk folder.
3. **Microsoft PowerPoint** installed (you export the PDFs from it).
4. **Python helper**: Claude runs `scripts/setup.sh` for you the first time (creates `~/.cache/cr-customer-call-decks/venv` with python-pptx, Pillow, pypdf and pypdfium2).
   - Windows only: Python 3.9 or newer must be installed first (python.org, tick "Add python.exe to PATH"). Without Git Bash, run `scripts\setup.ps1` in PowerShell instead.
5. **Connectors in Claude**: Atlassian (Confluence) and Google Drive turned on. On Windows the Google Drive connector is also how Claude gets the Drive links at the end.
6. Only if you use the automatic PDF export (fallback):
   - Mac: macOS asks whether Claude may control PowerPoint › Allow, and PowerPoint asks for access to `Downloads/CR Customer Call Decks` › Grant. Both are asked once.
   - Windows: nothing to allow; PowerPoint runs in the background.

Check: ask Claude "run the call decks doctor"; every line should say OK.
