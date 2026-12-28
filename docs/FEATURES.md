# Features

User-facing behavior of `index.html` on `main`. The test column names a check in `tests/unit.test.mjs` or `tests/browser.spec.js`.

| Feature | Where | Test |
| --- | --- | --- |
| Choose Switzerland or Germany. Other countries show Coming soon. | `ph-country`, `OUTPUT_PROFILES`, `renderCountryGrid`, `selectCountry` | Browser test opens the country screen. Unit test checks which profiles are `ready`. |
| Drop or browse for CSV, XLS, or XLSX. | `ph-upload`, `handleFiles`, `parseFile`, `detectHeaderRow` | Browser test loads `tests/fixtures/sample.csv` and an `.xls` file. Unit test checks header detection and `parseFile`. |
| Pick a sheet when the workbook has more than one. | `openSheetModalMulti`, `getSheetSummaries`, `defaultSheet` | No browser coverage. `defaultSheet` prefers a sheet named `GoodsItems`. |
| Detect a consignment file and skip the mapping board. | `isConsignmentFile`, `readGoodsItemsSheet`, `extractRowsConsignment`, `showConfigureForConsignment` | Unit test reads a `GoodsItems` sheet and checks the name rule. |
| Match source columns to output fields by clicking or dragging. Required fields block Continue. | `renderPool`, `renderTargets`, `assign`, `toggleSkip`, `goConfigure`, `FIELDS`, `FIELDS_DE` | Browser test maps the sample file and reaches Anzahl. |
| Save a column mapping in this browser and apply it the next time the same headers arrive. | `saveProfile`, `bestProfile`, `applyProfileData`, `doGenerateLD` | Browser test checks `localStorage` after Generate, reloads the same CSV, and lands on Anzahl. Unit test checks name matching, order, and the cap of 25. |
| Enter Anzahl, answer the date dialog, and build the output. Invoice, preference, and currency dialogs open only when those fields are not mapped. | `generate`, `submitDate`, `submitPR`, `submitCurrency`, `submitInvoice`, `doGenerateLD`, `doGenerateDE`, `extractRowsLD`, `extractRowsDE` | Browser test fills Anzahl and the date, then sees the review grid. Unit test checks `resolvePR`. |
| Review, edit, undo, replace an HS code, and consolidate from the grid. | `showEditPhase`, `downloadFromGrid`, `downloadCSV`, `_applyConsolidation` | Browser test reads the grid values and downloads xlsx. Consolidation sums are covered by the unit test of `consolidateRows`. |
| Look up an HS code from a reference file or a URL in Settings. | `parseHsDb`, `lookupHs`, `onHsToggle`, `openHsModal`, `loadSettings` | Unit test parses a reference sheet and looks up a SKU. |
| Open a previous file from the Consolidate shortcut. | `ph-consolidate`, `runConsolidateToEdit` | Not covered in the browser. The group-and-sum rule is the `consolidateRows` unit test. |

## Output format engine

The country list is unchanged. `ph-format` paints a template and Save profile downloads a `.ucprofile.json` file. Switzerland and Germany still use `extractRowsLD` and `extractRowsDE`.

| Behavior | Where | Test |
| --- | --- | --- |
| A format is a named list of blocks. Each block has a column, a start row, a header, a source (client file, fixed value, or ask at conversion), a field type, and options. | `normalizeOutputProfile`, `placeOutputBlock` | Unit test builds a profile and reads the block back. |
| Field types use the `metier-` prefix. Tariff number is required. `placeOutputBlock` still allows each type once, except Other. A profile saved from the paint screen sets `repeatTypes` and may repeat a type. | `outputFormatFieldTypes`, `validateOutputProfile` | Unit test checks the 16 types, the required tariff, the once-only placement, and a repeated type on a paint profile. |
| Two blocks cannot share a cell. A refused move leaves the block where it was. Removing a block frees the cells. Fixed rows at the top count as occupied. | `placeOutputBlock`, `moveOutputBlock`, `removeOutputBlock` | Unit test covers overlap, a refused move, and fixed rows. |
| Tariff number restores leading zeros up to 8 digits and does not shorten a longer code, unless a painted header sets `options.paint.digits` to a length from 1 to 20. The switch is on unless the profile turns it off. An empty tariff number is rejected. Switzerland and Germany still use `formatHsCode` (8 digits). | `applyOutputField` calls `ofApplyTariff` | Unit test pads `1234`, keeps 12 digits, and pads a painted code to a typed length such as 12. |
| A painted date column can use `DD.MM.YYYY`, `YYYY-MM-DD`, `DD/MM/YYYY`, and the extra formats `MM/DD/YYYY`, `DD-MM-YYYY`, `YYYY.MM.DD`, `YYYY/MM/DD`, `DD.MM.YY`, `DD/MM/YY`, `YYYYMMDD`. A compact value such as `24122026` is read as day, month, year when it is not a valid `YYYYMMDD` date. An unreadable value stays as it is. | `ofPaintDate` | Unit test formats one date in every listed pattern, and converts a mixed column. |
| Each painted field shows the small arrow that the data follows the table. If empty is offered for every field type. Completing a value-mapping line adds a new empty line. After Save profile, the editor shows the loaded profile name. Save lists the current columns. | `placeRelPins`, `renderPanel`, `openSave` | Browser test checks the arrows, three mapping lines, If empty on several types, and the loaded profile name. |
| Generate test output writes the whole uploaded file as `.xlsx` after at least one column has a type. Unconfigured columns keep their values. Two columns of the same type keep their own settings. | `downloadTest`, `buildOutput` | Unit test builds a partial profile. Browser test downloads the file and reads every cell. |
| Origin, preference, amounts, dates, and goods text use the existing converters. | `applyOutputField` calls `sanitizeText`, `resolvePR`, `fmtNumStr`, `fmtDate` | Unit test compares results with those functions. |
| A model workbook with more than one sheet is refused. The client upload still asks which sheet to use. | `rejectMultiSheetModel`, `checkModelFile` | Unit test checks the message and that `parseFile` still reads a two-sheet file. |
| The format engine can still read and write `ld_output_formats_v1`. The paint screen does not. Column mappings in `ld_profiles_v1` are left alone. | `saveOutputFormat`, `loadOutputFormats` | Unit test checks the cap, replacement, and the other key. |
| Save profile downloads a `.ucprofile.json` file with the name, painted headers, settings, output format, consolidation, and model table cells (`layout.R`, `layout.C`, `layout.cells`). It writes nothing to the browser. | `profileForFile`, `downloadProfile`, `exportOutputFormat` | Unit test builds the file and checks that `ld_output_formats_v1` stays absent. Browser test saves and reads the downloaded file. |
| Open profile on the configurator landing screen reads a profile file and restores the grid, painted zones, header settings, output format, consolidation, cell mapping, and name, without the original sample file. Dropping that sample file again starts a new profile. A broken file, a file with no name, or a file with no cells shows an error and changes nothing. Older profile files without consolidation keep the previous grouping default. | `openProfileText`, `openStoredProfile` | Unit test opens a packed profile and rejects broken JSON, a missing name, and missing cells. Browser test covers the full save, reload, open, edit, and save-again flow. |
| Each profile chooses XLSX or CSV. CSV also chooses `;` or `,` and Windows-1252 or UTF-8. Those values are stored in the profile file. | `pfToEngine`, `normalizeOutputProfile`, `buildOutputTable` | Unit test saves, loads, and validates the format fields. Browser test toggles CSV and XLSX and reopens the file. |
| Consolidation on a painted profile is Off, Light, or Full. Light keeps the full description and may add rows. Full joins the description in one cell. Goods description joins and, in Light, splits at Max characters by default. After consolidation the output grid drops trailing empty rows. Grouping fields are the typed headers, chosen in order after every header has a type. | `groupPaintedRecords`, `renderOutputGrid`, `consolidateOutputRows` | Unit test covers off, light with a custom limit, full, goods splitting, criteria selection, and a 50-row trim. |
| A header and its data cells can sit anywhere on the sheet. A normal click deselects the header. The header assign handle is a direction-neutral connector dot. Dragging it draws an arrow that follows the pointer, and every non-header cell in the zone between the header and the tip is highlighted. On mouseup the frozen arrow stays on the released cell and keeps the drag direction. Confirming assigns exactly those highlighted cells to that header. Hovering Unlimited in this direction previews the continuation of the zone to the visible edge, including up, down, left, and right. Confirming Unlimited leaves one infinity mark on the last visible cell and no stop mark on that range. Cells outside the highlighted zone keep their header and their stop or unlimited state. A fixed range shows a fine arrow on a stop bar. Selecting a header highlights the data cells already assigned to it. Grouping fields are chips that can be dragged into a cascade. The stop and infinity marks are compact corner badges on the last cell of a range, or on the last visible cell when the range is unlimited. A single assigned cell, including Ask at conversion, is filled once. | `assignHeaderData`, `pfToEngine`, `renderOutputGrid` | Unit test places a header in B3 and a single cell in C3 with 50 client rows, assigns a zone that skips header cells, and checks that an unlimited assign leaves no fixed leftover on that column. Browser test confirms the preview popover with the mouse, including a drag up and left, a rightward frozen arrow, and unlimited badges. |
| Consolidation groups by tariff number, origin, and preference, and sums value, weights, and quantity. It still runs when the optional columns are absent. | `consolidateOutputRows` calls `consolidateRows` | Unit test sums two rows and ignores currency. |

## Limitations

Checked against `index.html` on `main`. Two items from the original list are wrong. Both are called out below.

`.xls` input is exported as `.xlsx`. `doGenerateLD` names the file `*_LINEDROP.xlsx`. `doGenerateDE` names it `*_DBH.xlsx`. The browser test uploads `lines.xls` and the download is `lines_LINEDROP.xlsx`. A CSV upload is also written as `.xlsx` on this path. CSV download is a separate button on the review grid, and that file is Windows-1252 (`toCP1252`).

There is no template import on the country screen. Output columns for Switzerland and Germany are still the fixed lists `LD_HEADER_TITLES` (21 columns) and `DBH_HEADERS` (16 columns). Saved mapping profiles store the source column names and apply only when the header list matches in length and order (`bestProfile`). The paint screen saves an output profile as a `.ucprofile.json` file and opens that file again with Open profile.

The Switzerland workbook does not contain the words passed only to `addRow` (TYP, TITLE, the column titles). `buildWorkbookLD` then paints a white fill by touching each cell, and the written file keeps the fill but not those words. Cells whose value is assigned again afterwards stay: the shipment reference, and every data cell. Measured by reading the xlsx from `buildWorkbookLD`. Germany assigns the header value again after the fill.

`'1.234'` is read as one point two three four, not as one thousand. `fmtNumStr` leaves the dot in place, turns the first comma into a dot, and calls `parseFloat`. So `'1,234'` is also 1.234, and `'1.234,56'` stops at 1.234. Neither symbol is a thousands separator. `parseFile` on the text `1.234` produces a value that `fmtNumStr` turns into 1.234. The browser grid shows `1.234` for the sample CSV.

Input CSV is not a general UTF-8 or Windows-1252 reader. Measured through `parseFile`:

- UTF-8 is decoded only when the file starts with a UTF-8 BOM. Without a BOM, `café` is read as `cafÃ©`.
- The byte `0xE9` (é in both Latin-1 and Windows-1252) is read as é.
- Bytes from `0x80` to `0x9F` are not translated. The euro sign (byte `0x80`) stays U+0080, not €.
- `runConsolidateToEdit` and `runConsolidate` do the same byte-by-byte read for `.csv`, and they assume a semicolon separator.

Other encodings are not supported. CSV that the app writes is Windows-1252, including the euro sign, via `toCP1252`.

A file with more than 200 columns is not refused. The only `200` values in the file are a z-index and a pixel width. `parseFile` returns 201 headers for a 201-column CSV.

Amounts and weights are not recognised by themselves on the mapping screen. `SYNONYMS` and `SYNONYMS_DE` list name variants for amount and weight, and a comment points at `bestAutoMapping`, but nothing reads those tables. Dropping headers named `amount` and `gross weight` leaves `S.mapping` empty. The consignment reader is different. `readGoodsItemsSheet` matches `Total Price`, `Total Gross Mass`, and `Total Net Mass` by header name. It does not look at the cell values.

Mappings are saved in this browser only. `storeProfiles` writes `localStorage` key `ld_profiles_v1` and keeps 25 profiles. There is no account and no export file on `main`.
