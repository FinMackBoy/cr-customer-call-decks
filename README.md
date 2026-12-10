# C&R Customer Call Decks

Builds the per-carrier customer service decks (`7S_CS_<Shop>_<Carrier>_v9.pptx` + `.pdf`) for a new shop from its Confluence integration page and files them in **Parcel Help Desk/<carrier>/<shop>/**.

## Use

Paste the integration page link and say "make the customer call decks". Claude:

1. reads the page and shows shop, email, bundle, logo and carriers for you to confirm;
2. copies the newest v9 deck of another shop per carrier and changes shop name, logo (grey, 60% transparency, inside the old logo's box), shop email (TBA if none), the outline on the sold bundle, and hides the returns slides;
3. runs automated checks and looks at previews of the title, bundles and layers slides;
4. waits for your review in `~/Downloads/CR Customer Call Decks/<shop>/`;
5. opens the decks in PowerPoint for you to check and export as PDF (File › Export, about 30 s each), checks the PDFs, copies both files to Drive (never overwrites), and lists every PPT, PDF and folder as Drive links (also saved as `links.html`).

## Setup (once, about 5 minutes)

See `skills/cr-customer-call-decks/references/setup.md`: Google Drive for desktop with a *Parcel Help Desk* shortcut in My Drive, Microsoft PowerPoint, the Atlassian and Google Drive connectors. Mac and Windows (Windows also needs Python 3.9+).

## Maintain

- New carrier folder: add a row to `skills/cr-customer-call-decks/references/carriers.json`.
- Tests: `~/.cache/cr-customer-call-decks/venv/bin/python -m unittest discover -s skills/cr-customer-call-decks/tests -v` (synthetic deck, no client data).

## Install

In Claude Code:

```
/plugin marketplace add FinMackBoy/cr-customer-call-decks
/plugin install cr-customer-call-decks@cr-customer-call-decks
```
