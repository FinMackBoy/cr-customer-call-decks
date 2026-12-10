# C&R Customer Call Decks

Makes the customer service decks a new shop sees on its onboarding call, one per carrier, as PowerPoint and PDF, and files them in Google Drive.

## How to use it

In Claude, paste the shop's Confluence integration page and ask:

> Make the customer call decks for this shop: https://sevensenders.atlassian.net/wiki/spaces/IMP/pages/…

Claude then works through these steps and stops twice for you (marked **You**):

1. **Reads the page** and shows what it found: shop name, shop email (TBA if none yet), bundle sold (Starter, Professional or Premium), logo, and the carriers.
   **You:** check the table and confirm. If the logo isn't on the page, Claude asks you to drop the file into the chat (PNG, JPG, SVG or PDF).
2. **Builds one deck per carrier.** It copies the newest deck (current version, v9 today) another shop has for that carrier and changes:
   - the shop name on every slide;
   - the logo on *Layers of Communication*, in grey at 60% transparency, inside the old logo's space;
   - the shop email on the same slide;
   - the black outline on *Bundles Overview*, moved to the bundle sold;
   - the returns slides, hidden (say "keep the returns slides" if you want them).
   It then runs automatic checks and looks at the changed slides.
3. **You: check and export (about 30 seconds per deck).** Claude opens every deck in PowerPoint for you. In each one:
   1. look through it (shop name, logo, email, bundle outline). If anything is wrong, tell Claude instead of exporting;
   2. Mac: **File › Export… › File Format: PDF**, keep the suggested name and folder, **Export**.
      Windows: **File › Export › Create PDF/XPS Document › Create PDF/XPS**, keep the suggested name and folder, **Publish**;
   3. close the deck (no need to save);
   4. when all are done, tell Claude **"PDFs done"**.

   Use **File › Export**, not Print: Export leaves out the hidden slides and makes small files (about 2–3 MB, ~35–41 pages). Print gives ~75 pages and about 14 MB.
4. **Checks your PDFs**: right name, right number of pages, sensible size. If one isn't right, Claude tells you which deck to export again.
5. **Puts both files in Drive** under `Parcel Help Desk/<carrier folder>/<shop>/`. Files already there are never replaced unless you ask.
6. **Gives you every link**: one table with the PowerPoint, the PDF and the Drive folder for each carrier, plus `links.html` in the Downloads folder to open in the browser or forward to the team.

Example of the final list:

| Carrier | PPT | PDF | Folder |
|---|---|---|---|
| bpost (BE) | [7S_CS_Shop_BPost_v9.pptx](#) | [7S_CS_Shop_BPost_v9.pdf](#) | [open](#) |
| CTT Express (ES) | not built: no Parcel Help Desk folder exists for CTT Express yet | | |

## Before the first run (once, about 5 minutes)

Works on Mac and Windows.


- Google Drive for desktop, signed in, with a shortcut to *Parcel Help Desk* in My Drive.
- Microsoft PowerPoint.
- Windows only: Python 3.9 or newer (python.org).
- The Atlassian and Google Drive connectors on in Claude.

Step-by-step: `references/setup.md`. To check everything, ask Claude to "run the call decks doctor".

## Good to know

- **Carriers without a folder** (e.g. CTT Express) can't be built until someone makes the first deck by hand. They show as "not built" in the list.
- **The source deck belongs to another client.** Only the slides above are changed, so if a shop-specific slide shows up (pick-up details, return frequency), tell Claude.
- **A new carrier folder?** Add a row to `references/carriers.json`.
- **A file still uploading** shows as "uploading" in the list. Ask Claude for the links again a minute later.

## For maintainers

- Everything that changes a deck is in `scripts/ccd.py` (`doctor`, `plan`, `build`, `open`, `pdfs`, `export` (automatic fallback), `publish`, `links`, `check`), so each run does the same thing.
- Tests on a made-up deck, with no client data: `~/.cache/cr-customer-call-decks/venv/bin/python -m unittest discover -s tests -v`
- After a change, bump `version` in `.claude-plugin/plugin.json` and publish the plugin to the org library again.
