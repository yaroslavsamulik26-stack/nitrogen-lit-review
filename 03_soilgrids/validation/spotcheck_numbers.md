# Spot-check: numbers (reference_ua.csv, README.md, compare CSVs)

Scope: mechanical check, no data files edited. Sources read from `/home/user/n-review/work/soilval/` (text, pdftotext output) with `python3 -I`.

## Counts by status

| Part | confirmed | mismatch | not_found | source_missing | total |
|---|---|---|---|---|---|
| 1a oblast humus, all X/XI/IX/UA06 rows (54) | 54 | 0 | 0 | 0 | 54 |
| 1b 20 random other rows (seed 42) | 20 | 0 | 0 | 0 | 20 |
| 2a SOC from humus, compare_oblast.csv | 6 | 0 | 0 | 0 | 6 |
| 2b README table numbers and site table | 3 | 0 | 1 | 0 | 4 |
| **all** | 83 | 0 | 1 | 0 | 84 |

Note on 2b: "confirmed" for numbers means the value appears in one of the four named CSVs (compare_oblast_metrics, compare_zone, compare_sites_summary, compare_profiles_summary) at the README rounding. 59 tokens were years or tour labels (2010, 2015, 2020) and are not counted as values. The site table was checked against compare_sites.csv (median columns).

## Mismatches

None.

## Not found

- README L18 token 1225 in table row: 1301 − 76 = 1225 (arithmetic holds); dedup count is not in any compare CSV, cannot be checked from them

## Method and notes

- 1a: UA01 (XI, PDF p.181 = `pd2020/p4.txt`, table Б.1, weighted mean = last column) and UA04 (X, `pd2020/3_2020.txt`, Б.1) parsed from text, all 22 + 24 oblasts confirmed. UA07 (IX, `pd2020/2_2015.txt`, section 3.1 text; the Б.1 table is an image in the PDF) and UA06 (`papers/w.txt`) checked against text only.
- 1a: XI-tour Харківська in Б.1 is printed as 4,30, reference 4.3 (same value, format only). Reference Волинська 1.54 etc. identical.
- 1b: sample of 20 drawn with random.Random(42).sample over the 167 rows that are not oblast-humus rows (includes 20 oblast N rows of Б.3). Site rows checked in: `khnau/d.txt` (UA09), `khnau/a.txt` (UA10), `khnau/b.txt` (UA11, C% → g/kg ×10; C:N recomputed and also in table 3), `khnau/c.txt` (UA12).
- Unit/definition caveats (status kept confirmed): UA11 soc_g_kg is C% ×10 — the paper does not state the C is organic. UA10 0.14 N is the Переліг 20 р. 10-20 cm value (the cell layout puts the label between rows; 10-20 cm is 0.14 for both cілина and переліг, so the label placement was checked by row order). UA07 and UA06 are text values.
- Soil-type ranges (rows 52, 59) come from descriptive text in XI report section 2.2, not measurements.
- Caution: the zone-level SoilGrids values in compare_zone.csv are identical across the X and XI tours for Полісся and Лісостеп (only the oblast set changes slightly). Not a README error, but it means tour-to-tour zone differences come from the measured side only.

## Full row-level results

See `spotcheck_numbers.tsv` (one row per check, with source location and value found).
