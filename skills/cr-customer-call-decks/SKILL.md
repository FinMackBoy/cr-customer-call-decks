---
name: cr-customer-call-decks
description: C&R Customer Call Decks - build the per-carrier customer service decks (7S_CS_Shop_Carrier_v9 .pptx + .pdf) for a new shop from its Confluence integration page (IMP space, "Shop ... D+R Integration"), file them in the carrier folder in Parcel Help Desk (one subfolder per shop) and list the links. Use whenever someone shares an integration page and asks for the CS decks, carrier decks, onboarding-call decks or "7S_CS" slides for a shop, asks which carrier decks are ready for a shop, or wants a shop's logo, email or bundle put into those decks, even if they don't say "skill".
---

# C&R Customer Call Decks

These decks are shown to new clients, so a wrong shop name, logo or bundle is a visible mistake. The work is split so that a tested script (`scripts/ccd.py`) does every file and slide change the same way each time, and you do what needs judgement: read the Confluence page, look at the previews and talk to the user. Don't open slide XML yourself; the script's report says what changed.

`PY=~/.cache/cr-customer-call-decks/venv/bin/python` on macOS, `PY=~/.cache/cr-customer-call-decks/venv/Scripts/python.exe` on Windows (Git Bash); `CCD=<this skill's folder>/scripts/ccd.py`. Everything below works the same on both; where they differ it says so.

## 0. Setup check (every run, takes a second)

Run `$PY $CCD doctor`. If python is missing, run `bash <skill>/scripts/setup.sh` first (on Windows without Git Bash: `powershell -ExecutionPolicy Bypass -File <skill>/scripts/setup.ps1`). If anything else says MISSING, walk the user through `references/setup.md` and stop until it passes.

## 1. Read the integration page and write the spec

Read the page with the Atlassian connector (`getConfluenceContent`, `content_format: markdown`, `detail: full`), read-only. Take from it:

| Spec field | Where on the page |
|---|---|
| `shop` | The page title before the first `:` or ` - ` (e.g. "Exampleshop"). Keep the shop's own spelling. |
| `carriers` | "Carrier & Label Setup" table: one entry per **carrier** (with its country). A carrier listed for several countries (PostNord DK/FI/SE) is one deck; two carriers in one country (Colissimo + Mondial Relay) are two decks. A carrier used only for returns still gets a deck. |
| `email` | "Customer Service" table, "CS e-mail address of the shop". Anything that is not an email address (pending, empty) → `"TBA"`. |
| `bundle` | "7S-Bundle sold": the ticked box (`[x]`) → `starter`, `professional` or `premium`. No tick or more than one: ask. |
| `logo` | "Shop logo" row (an attached image). Get the file if the connector can; otherwise ask the user to paste or drop the logo in the chat (a pasted image arrives with a file path) and use that path. PNG, JPG, SVG or PDF all work; a white background is made transparent. Never use a logo found on the web. |

Write `~/Downloads/CR Customer Call Decks/<shop>/spec.json`:

```json
{"shop": "Exampleshop", "shop_folder": "Exampleshop", "email": "TBA", "bundle": "professional",
 "logo": "/abs/path/logo.png", "logo_transparency": 60, "logo_greyscale": true, "keep_returns": false,
 "carriers": [{"carrier": "bpost", "country": "BE"}, {"carrier": "PostNord", "country": "DK"}]}
```

If the shop name has a character a file name can't hold (`/ : * ? " < > |`), add `"file_shop"` with a safe spelling for file and folder names and confirm it with the user; the slides keep `shop`. The logo is made grey by default (team style: grey logo at 60% transparency); set `logo_greyscale: false` only if the user asks for a colour logo.

`keep_returns` stays `false` (returns slides hidden) unless the user says otherwise. `logo_transparency` is a percentage (60 = the team default).

Show the user one short table: shop, email, bundle, logo file, and each carrier with its country. Ask them to confirm before building. This is the cheapest place to catch a misread page.

## 2. Plan

`$PY $CCD plan --spec <spec>` resolves each carrier's Parcel Help Desk folder (`references/carriers.json`) and picks the newest deck of the current version from another shop as the source. It flags:
- a carrier with no folder or no deck (e.g. CTT Express): tell the user; it can't be built until a first deck exists. If a carrier name isn't in `carriers.json`, look up its folder name in Parcel Help Desk and add a row (this file is shared with the team, so keep it tidy).
- a target folder that already has files: ask before going on, because publishing never overwrites without `--overwrite`.

## 3. Build and look

`$PY $CCD build --spec <spec>` (≈1 min per deck, run it in the background for many carriers). For each deck it copies the source into the staging folder and:
1. replaces the old shop name everywhere (title slide, text, notes), including names Office split over several runs;
2. moves the black outline on "Bundles Overview" to the sold bundle and leaves one bundles slide visible;
3. on "Layers of Communication" puts the logo into the old shop logo's place, fitted inside that space with its proportions kept, in grey with `logo_transparency` applied, and sets the shop email (TBA without a link, a real address as a mailto link);
4. hides slides about returns;
5. runs the checks and renders three previews (title, bundles, layers).

Read the printed report, including any `note:` lines (logo background removed, small logo, long name). Then open the three preview images of every deck (they are small) and look: the logo inside the top box and not touching its border, the outline around the right column, the shop name on the title. If a check failed or a preview looks wrong, say what and fix it (change the spec and rebuild that carrier with `--only <carrier>`). Don't hand-edit a deck to get past a check.

Also scan the replacement list in the report: a short or common old shop name (e.g. "Remember", "Edel") can match ordinary words. If a replacement looks wrong, tell the user.

## 4. User review and PDFs (the user's part, about 30 seconds per deck)

The user exports the PDFs by hand: PowerPoint's File › Export makes PDFs of about 2–3 MB, while the scripted export can only make print-size ones (about 14 MB). Review and export happen in one go, while the decks are open anyway.

Run `$PY $CCD open --spec <spec>`. It opens every built deck that has no PDF yet in PowerPoint and prints the steps (the menu path differs: Mac File › Export › PDF, Windows File › Export › Create PDF/XPS). Pass those steps on as they are, plus the staging folder (`~/Downloads/CR Customer Call Decks/<shop>/`):

1. Look through the deck (shop name, logo, email, bundle outline). If something is wrong, say so and don't export it.
2. File › Export… › File Format: PDF; leave the name and folder as suggested; Export.
3. Close the deck without saving.
4. Say "PDFs done".

Then wait. If the user reports a problem in a deck, fix it through the spec and `build --only <carrier>`, never by hand, and run `open --only <carrier>` again.

## 5. Check the PDFs

When the user says the PDFs are done, run `$PY $CCD pdfs --spec <spec>`. For each deck it:
- finds the exported PDF and gives it the standard name `7S_CS_<Shop>_<Carrier>_v<N>.pdf` (the Export dialog sometimes names it `….pptx.pdf`);
- checks the page count against the visible slides. More pages means the hidden slides got in (Print instead of Export, or "Include hidden slides" ticked): ask the user to export that deck again;
- notes a file over 8 MB (probably not File › Export);
- renders the title, bundles and layers pages from the PDF (`pdf_slideN.png`, printed as "look at:"). Look at these: they are what the client will see. On a Mac the build previews come from Quick Look, which misdraws grouped shapes (the Mondial Relay template shows no boxes there); on Windows they come from PowerPoint itself. Either way the PDF pages are the final word.

Go on only when every line says OK. Fallback, if the user can't export by hand: `$PY $CCD export --spec <spec>` makes the PDFs through PowerPoint automatically, without hidden slides but at print size (~14 MB). On a Mac, the first time, PowerPoint asks for access to the staging folder (Grant).

## 6. Publish to Drive

`$PY $CCD publish --spec <spec>` creates `Parcel Help Desk/<carrier folder>/<shop folder>/` through Google Drive for desktop and copies the .pptx and .pdf in. It re-runs the checks first and refuses decks that fail. It never replaces a file that is already there unless the user asked (`--overwrite`).

## 7. Links for the user

Drive for desktop needs a minute or two to upload. Then run `$PY $CCD links --spec <spec>`. It reads each file's Drive id from Drive for desktop (no search, no guessing) and prints one table, every carrier from the page in order, with the PowerPoint, the PDF and the Drive folder as links, and a "not built" row for carriers without a deck. It also saves `links.md` and `links.html` in the staging folder. If it says files are still uploading (exit code 3), wait a minute and run it again.

**Windows:** Drive for desktop doesn't expose Drive ids there, so `links` stops with exit code 4 and lists the folders and files it needs, also written to `drive_ids.json` in the staging folder. Look each one up with the Google Drive connector (search by exact name, check the parent is the right carrier and shop folder; never guess between two hits), write the ids into that file and run `$PY $CCD links --spec <spec> --ids <staging>/drive_ids.json`. A file the connector can't find yet is still uploading: wait a minute.

Paste the table into your answer as it is, and point the user to `links.html` (opens in the browser, easy to forward to the team). Never write a link yourself: a file the command lists as uploading gets "uploading, check again in a minute".

## Notes

- The source deck belongs to another client. Its slides beyond the ones changed here (e.g. return frequency, pick-up details) may still describe that client; returns are hidden for this reason. If the user mentions other shop-specific slides, say so rather than assuming they're generic.
- Version: the newest version number in the carrier folder is used (v9 today); when a v10 appears it's picked up without changes here.
- Everything here is internal company data: keep it in the connectors and Drive, never in other web services.
