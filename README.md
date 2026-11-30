# Library New Acquisitions Newsletter

## Overview

A small web tool that turns the monthly acquisitions export from the library system into an email newsletter. Every title is formatted in APA Style (7th edition), followed by its location and call number. The tool was developed with AI assistance.

## Demo

🔗 **[Live Demo](https://thomasgerdes.github.io/library-new-acquisitions/)**

## How it works

1. **Load the export** – choose month and year and select the Excel export (`.xlsx`, `.csv` also works).
2. **Check the data** – all titles are shown as they will appear in the newsletter. Titles with missing or unclear data are flagged and can be corrected directly.
3. **Copy into the email** – copy the subject line and the formatted list and paste them into a new email.

## Features

- APA 7 references: initials, up to 20 authors, editors marked “(Ed.)”/“(Eds.)”, editions from the 2nd onward, volume numbers
- Titles as catalogued, with “ : ” turned into “: ” and the first word of the subtitle capitalised
- Translators, honourees and authors of forewords are left out
- Sorted by first author or editor; titles without one are sorted by title
- Location and call number in grey; DOIs shown and linked in blue, otherwise “Online” linked to the URL
- Email-safe HTML (Aptos/Arial, 11 pt, inline styles) that keeps its formatting in Outlook, Gmail and other email programs
- Checks for missing titles, years, locations, links and roles before the list is copied
- Subject line in the form `[Library Info] New Acquisitions November 2026`

## Expected input

The first worksheet of the Excel export with these columns (extra columns are ignored):

| Column | Content |
|---|---|
| `Verfasser_GND`, `Verfasser_ohne_GND` | Authors with and without GND link |
| `WeitereVerf_GND`, `WeitereVerf_ohne_GND` | Further authors |
| `SonstPers_GND`, `SonstPers_ohne_GND` | Other persons with role in brackets, e.g. `[HerausgeberIn]` |
| `Titel+Zusatz` | Title and subtitle |
| `GesamttitelMBW` | Series title, used if the title is missing |
| `Ausgabe` | Edition statement |
| `Verlag`, `Jahr` | Publisher and year |
| `Standort+Signatur+AUI` | Location and call number, e.g. `SST: SUB SIG: MS 1290 Joas 2025 AUI: u` |
| `DOI`, `URL` | Links |
| `Körperschaft3100` | Corporate body, used if there is no person |

## Privacy

The file is read and processed in the browser only. Nothing is uploaded or stored, and the repository never contains export data (`.xlsx` and `.csv` files are excluded via `.gitignore`).

## Technical Details

- **Architecture**: Static site (`index.html`, `style.css`, `app.js`) served via GitHub Pages
- **Dependencies**: None – Excel files are read with the browser's built-in decompression
- **Browser support**: Current versions of Chrome, Edge, Firefox and Safari

## References

- [APA Style – References](https://apastyle.apa.org/style-grammar-guidelines/references) - Reference formatting guidelines
- [K10plus format documentation](https://format.k10plus.de/) - Catalogue fields of the export

## Credits

- **Author**: Thomas Gerdes
- **License**: MIT
- **Repository**: [GitHub](https://github.com/thomasgerdes/library-new-acquisitions)
