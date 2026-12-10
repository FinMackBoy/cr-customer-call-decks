# One-time setup (per teammate, about 5 minutes)

The decks are ~25 MB, above the 10 MB the Google Drive connector can download, so the skill works through **Google Drive for desktop** on your Mac.

1. **Google Drive for desktop** installed and signed in with your Seven Senders account (drive.google.com/drive/downloads).
2. **Parcel Help Desk shortcut in My Drive.** In Google Drive in the browser, find the folder *Parcel Help Desk*, right-click › Organise › *Add shortcut* › My Drive. After a minute it shows in Finder under Google Drive › My Drive › Parcel Help Desk.
3. **Microsoft PowerPoint** installed (you export the PDFs from it with File › Export).
4. **Python helper**: Claude runs `scripts/setup.sh` for you the first time (creates `~/.cache/cr-customer-call-decks/venv` with python-pptx and Pillow).
5. **Connectors in Claude**: Atlassian (Confluence) and Google Drive turned on.
6. Only if you use the automatic PDF export (fallback): macOS asks whether Claude may control PowerPoint → Allow, and PowerPoint asks for access to `Downloads/CR Customer Call Decks` → Grant. Both are asked once.

Check: ask Claude "run the call decks doctor"; every line should say OK.
