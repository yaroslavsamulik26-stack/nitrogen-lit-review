# Spot-check чисел: ro / fr / bg

Вибірка: `random.Random(42)`, без вилучень. Точки: 25 з `points/ro.jsonl`, 15 з `points/bg.jsonl`, 15 з `points/fr.jsonl` (з 80, без обмежень по дослідах). Рядки: по 10 з `raw/{ro,fr,bg}.jsonl`, перевірялись y0, yN і ae (ae перераховано з y0, yN і меж дози). Дані не змінено.

Усього перевірок полів: 122 (точки 55, рядки 67). Файл з даними: `spotcheck_numbers.tsv`.

## Остаточний підсумок (збігається з `spotcheck_numbers.tsv`, перераховано 2026-12-23)

| status | ro | fr | bg | всього |
|---|---|---|---|---|
| confirmed | 41 | 19 | 28 | 88 |
| computed | 7 | 1 | 17 | 25 |
| source_value_kept | 1 | 0 | 0 | 1 |
| no_value_in_data | 2 | 6 | 0 | 8 |
| **разом** | 51 | 26 | 45 | 122 |

Значення статусів: `confirmed` число є в джерелі; `computed` число не надруковано в джерелі, його обчислили ми зі значень, які в джерелі є (середнє по комірках таблиці, AE за формулою), входи й формула вказані в колонці `note`; тому це не `not_found`: вхідні числа знайдено, а саме середнє в тексті не стоїть; `source_value_kept` значення джерела лишено, хоча перерахунок дає інше (ro#40, 13,1 проти 13,4); `no_value_in_data` рядок без числа, перевіряти нічого. Статусів `mismatch`, `not_found_in_text` і `source_file_missing` у TSV більше немає: їх було 1, 7 і 2 у первинній версії (таблиця нижче), після виправлень їх закрито (деталі в розділі «Після виправлень»).

## Первинний підсумок за статусами (до виправлень, історичний)

| status | ro | fr | bg | всього |
|---|---|---|---|---|
| confirmed | 41 | 17 | 27 | 85 |
| computed | 8 | 1 | 10 | 19 |
| mismatch | 0 | 0 | 1 | 1 |
| not_found_in_text | 0 | 0 | 7 | 7 |
| source_file_missing | 0 | 2 | 0 | 2 |
| no_value_in_data | 2 | 6 | 0 | 8 |

`no_value_in_data`: рядок у даних без числа (y0, yN, ae порожні), перевіряти нічого. Статус додано понад шість заданих.

## Невідповідності (mismatch)

- **Болгарія / raw bg_cpcb_wheat (archival data) / y0 (1963-70 average)**: дані 3.845, джерело 3.824 (Table 2: 382.4 kg/da, Calcareous Chernozem), Table 2, p. 79 (bg/txt/cpcb1076.txt). diff 0.021 t/ha, inside the +-0.05 tolerance but not the same number; 3.845 not found in text

## Не знайдено в тексті (not_found_in_text)

- Болгарія / raw bg_gerasimova2024_wheat / y0 (N0): дані 2.359. value not present; averages in Table 2 differ (bg/txt/yjfj8153.txt)
- Болгарія / raw bg_gerasimova2024_wheat / yN (N120P80): дані 6.212.  (bg/txt/yjfj8153.txt)
- Болгарія / raw bg_koteva_wheat / y0 (T0): дані 1.94. searched 1.94 / 194x; not in yield tables (bg/txt/koteva2013.txt)
- Болгарія / raw bg_koteva_wheat / yN (T2): дані 4.38.  (bg/txt/koteva2013.txt)
- Болгарія / raw bg_naskova_rapeseed / y0 (control): дані 2.113.  (bg/txt/bjssae_rape.txt)
- Болгарія / raw bg_naskova_rapeseed / yN (N150): дані 3.157.  (bg/txt/bjssae_rape.txt)
- Болгарія / raw bg_cpcb_wheat (archival data) / yN (N60 variant, 1971-75 or mixed): дані 3.748.  (bg/txt/cpcb1076.txt)

## Файл джерела відсутній

- Франція / new Bouchard2022_2021 (tel-04051502) / yield N0: дані 3.28. (no file: tel-04051502 not downloaded)
- Франція / new Bouchard2022_HouvinHouvigneul (tel-04051502) / yield N250: дані 12.68. (no file: tel-04051502 not downloaded)

## Обчислені значення з розбіжністю

- Румунія / raw ro#40 (Esential role of crop rotation) / ae (kg/kg): дані 13.1; recomputed from y0/yN = (3.86-2.52)/100 = 13.4; source 13.1 uses its own difference column; discrepancy 0.3
- Болгарія / raw bg_gerasimova2024_wheat / ae (kg/kg): дані 32.1; arithmetic ok, but inputs not in source
- Болгарія / raw bg_koteva_wheat / ae (kg/kg): дані 17.4; inputs not in source
- Болгарія / raw bg_naskova_rapeseed / ae (kg/kg): дані 7.0; inputs not in source

## Примітки

- Одиниці: kg/ha÷1000 = t/ha; kg/da×0.1 = t/ha; q/ha×0.1 = t/ha (Lovasz, agl201219). Округлення ±0.05 t/ha враховано.
- Середні значення, які дані дають як mean по варіантах (Uhr 2016, Panayotova 2015/2018, Habbib fr row 1, Gerdzhikova), перераховано з таблиць: збіглися.
- Блок Debaeke 1998 (Table 7) в тексті має OCR-символ «±» замість десяткової крапки («2±47» = 2.47). Перевірено вручну; варто звірити з PDF.
- nmax_value не перевірявся окремо: в даних це модельна оцінка, а не число з тексту.

## Після виправлень (2026-12-23)

Невідповідності з'ясовано, дані змінено лише там, де знайдено помилку (деталі в `fixes_after_audit.md`). Статуси в `spotcheck_numbers.tsv` оновлено.

| status | ro | fr | bg | всього |
|---|---|---|---|---|
| confirmed | 41 | 19 | 28 | 88 |
| computed | 7 | 1 | 17 | 25 |
| source_value_kept | 1 | 0 | 0 | 1 |
| no_value_in_data | 2 | 6 | 0 | 8 |

- BG «не знайдено в тексті» (7) і «mismatch» (1): це середні, які обчислив агент (Gerasimova 2024 yjfj8153, Koteva 2013 пшениця, Naskova 2019 ріпак, cpcb1076 пшениця); входи знайдено в Табл. 2, 3, 4 і 1/6/9/10 відповідних статей, формули додано в `notes` і поле `y0yN_derivation`. Для Naskova spot-check дивився не той файл (bjssae_rape.txt замість novo571.txt). Значення 3.824 у cpcb1076 є однією коміркою Табл. 2, а 3.845 є середнім 8 комірок.
- Румунія, ro#40 (agl201219): AE 13.1 є значенням джерела (колонка різниць); перерахунок з округлених y0 і yN дає 13.4; значення джерела лишено.
- Франція, Bouchard 2022: PDF дисертації завантажено з HAL, обидві точки (N0 3.28 і N250 12.68) підтверджено.
- Під час звірки з джерелом знайдено помилку, якої spot-check не вибрав: у 22 точках Yordanova 2024 врожай було поділено на 1000 двічі (0.001-0.005 т/га); виправлено за Табл. 2, с. 248.
