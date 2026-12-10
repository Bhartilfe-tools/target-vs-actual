# Partner-wise persistency data

Builds `partner-data.js` (the partner tables on the channel tabs) from the monthly partner-wise workbook.

```
python3 parse.py CAB.xlsx partners.json [BANCA.xlsx]   # also writes partners_checks.txt
python3 build_js.py partners.json ../../partner-data.js "CAB & BANCA partner-wise workbooks, data up to <Mon'YY>" CAB,Banca
```

`parse.py` checks the workbook (partner rows vs total rows, copy-pasted rows, rows swapped between partners) and
lists anything odd in `partners_checks.txt`; read that before publishing. Known source-sheet swaps are corrected in
the `SWAPS` list. The last argument of `build_js.py` lists the channels to publish (add `CAB` once its data is verified).

## Monthly update from the "Partner wise 13M to 61M ... Closing" file (from Nov'26)

From Nov'26 the data comes as one closing snapshot per month (Base / Plan / Actual / Final / DRR / VoP / YOY / LY per
cohort). Add the month on top of what is already in `partner-data.js`:

```
python3 add_month.py "CAB & BANCA Partner wise 13M to 61M Nov26 Closing.xlsx" "Nov'26" ../../partner-data.js --use-file-ly
```

It uses **Final** as the month's persistency, checks partners against the total rows, and compares the file's LY
column with the same month last year already on the site; with --use-file-ly (agreed from Nov'26) the file's LY replaces the site's where they differ.
New spellings of partner names go in `NAMES`.
