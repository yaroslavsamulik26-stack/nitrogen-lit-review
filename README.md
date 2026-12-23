# nitrogen-lit-review

Огляд літератури про вплив мінерального азоту на врожай і якість польових культур (пшениця озима і яра, кукурудза на зерно, ячмінь ярий і озимий, овес, жито, соняшник, ріпак озимий і ярий, соя) у Степу, Лісостепу й Поліссі України. Основне: агрономічна ефективність азоту (AE, кг продукції на 1 кг N д.р.), доза, після якої приросту немає (Nmax), різниця богара і зрошення, ефект підживлення по мерзлоталому ґрунту. Навколо цього три додаткові блоки: квадратичні криві доза → врожай, перевірка SoilGrids незалежними даними по Україні і фокусний огляд Румунії, Франції та Болгарії з переліком факторів, які називають автори. Кожне число має джерело і позначку, звідки воно взяте (повний текст, реферат, пошуковий фрагмент).

## Карта репозиторію

| Тека | Що там | Головний файл | Як перебудувати |
|---|---|---|---|
| [01_ukraine_review](01_ukraine_review/README.md) | Огляд по Україні: сирі дані, нотатки, аудит | `01_ukraine_review/nitrogen_review.xlsx` | `python3 01_ukraine_review/build.py` |
| [02_curves](02_curves/README.md) | Точки доза → врожай, підгонка, зведені криві | `02_curves/nitrogen_curves.xlsx` | `python3 02_curves/fit_curves.py` |
| [03_soilgrids](03_soilgrids/README.md) | SoilGrids по областях і зонах; `validation/` з перевіркою на виміряних даних | `03_soilgrids/ANALYSIS.md`, `03_soilgrids/validation/README.md` | `python3 03_soilgrids/soilgrids_oblasts.py`, потім `stats_metrics.py` |
| [04_ro_fr_bg](04_ro_fr_bg/README.md) | Румунія, Франція, Болгарія: огляд, фактори, криві | `04_ro_fr_bg/review.md`, `04_ro_fr_bg/ro_fr_bg_review.xlsx` | `python3 04_ro_fr_bg/build_ro_fr_bg.py` |
| [docs](docs/) | План робіт, статус, перевірка посилань, нотатки по підручниках і джерелах | [docs/PLAN_2026-12.md](docs/PLAN_2026-12.md), [docs/STATUS.md](docs/STATUS.md) | `python3 docs/check_links.py` |

Порядок збірки, якщо змінюються вхідні дані: `02_curves`, потім `01_ukraine_review` (читає xlsx кривих), потім `04_ro_fr_bg` (читає функції і точки з `02_curves`). `03_soilgrids` від інших блоків не залежить.

## Ключові результати

Числа взято з README і xlsx відповідних блоків.

**01 Україна.** 223 рядки сирих даних (219 після злиття дублів), 180 джерел, 39 груп культура × зона × водний режим; повний текст прочитано для 124 рядків. Медіани AE за чистим N (кг/кг): озима пшениця Лісостеп 16,3 (12,0–22,7), Степ 9,7 (1,8–28,2); кукурудза Лісостеп 20,6, Степ 4,2 (на зрошенні 19,7). Для кукурудзи й озимої пшениці Лісостепу стелю в межах випробуваних доз не досягнуто.

**02 Криві.** 2158 точок, 743 досліди, 351 з підігнаною кривою, 23 зведені криві. Квадратична модель; Nmax не визначається, якщо лежить за межею випробуваних доз. Вибірка 45 точок звірена з повними текстами: 45 з 45 підтверджено після ручної перевірки 9 тривог (їх позначив автоматичний перевіряльник Haiku; усі виявилися хибними).

**03 SoilGrids.** Зональної різниці за азотом і гумусом SoilGrids майже не дає: медіани 5–30 см у трьох рівнинних зонах 2,41–2,62 г/кг N і 4,17–4,30 % гумусу, а розкид усередині зони (P10–P90) набагато більший. Проти виміряного (звіти Держґрунтохорони, X і XI тури) SoilGrids завищує органічний вуглець на ріллі приблизно на 84–87 % при збігу глибин 0–20 см (65–67 % для 0–30 см); N перевірено лише на 3 ділянках ріллі (SoilGrids вищий на +71 %, від +54 до +99 %; околиця 15 км) і в 14 розрізах Кіровоградщини (в 1,63 раза, тобто +63 %; на ріллі 7 розрізів те саме). Висновок: як абсолютний вхід для дози N SoilGrids не годиться.

**04 Румунія, Франція, Болгарія.** 96 досліджень, 2240 точок після фільтра (з них 1737 озима пшениця і кукурудза в Румунії та Болгарії; у Франції 76 точок). Зведений Nmax озимої пшениці: Румунія 190 кг/га (на межі доз), Болгарія 178 кг/га. Рік і погода є змінною в 69 з 96 досліджень, опади в 38, тип ґрунту описано в 86, але як змінну його беруть у 12, гранулометрію в 0. У 68 з 85 румунських і болгарських рядків авторської моделі немає; французькі роботи спираються на баланс COMIFER, NNI і STICS.

## Контроль якості

Кожен блок пройшов аудит критиками (агенти Sonnet) і вибіркову перевірку чисел. Усі аудитні файли лежать у репозиторії.

| Блок | Що зроблено | Файли |
|---|---|---|
| 01 | Критик фактів (25 рядків звірено з повними текстами), критик метаданих (DOI, роки, дублікати), хвиля 3 звірки (20 рядків), `validate.py` (помилок 0, попереджень 4) | [critic_facts](01_ukraine_review/audit/critic_facts.md), [critic_meta](01_ukraine_review/audit/critic_meta.md), [fixes_wave3](01_ukraine_review/audit/fixes_wave3.md), [AUDIT_SPEC](01_ukraine_review/audit/AUDIT_SPEC.md) |
| 02 | Вибірка 45 точок за повними текстами: 45 з 45 підтверджено після ручної перевірки 9 тривог Haiku | [SPOTCHECK](02_curves/SPOTCHECK.md), [spotcheck_result.tsv](02_curves/spotcheck_result.tsv) |
| 03 | Критик фактів і критик чисел (633 числа в README і ANALYSIS, 0 непідтверджених); для validation критик змісту і перевірка чисел (54 з 54 обласних значень гумусу і 20 з 20 випадкових рядків підтверджено) | [audit_critic_facts](03_soilgrids/audit_critic_facts.md), [audit_critic_numbers](03_soilgrids/audit_critic_numbers.md), [validation/audit_critic_content](03_soilgrids/validation/audit_critic_content.md), [validation/spotcheck_numbers](03_soilgrids/validation/spotcheck_numbers.md) |
| 04 | Критик змісту і методики, вибірка 122 перевірок полів, `check_review_numbers.py` (281 перевірка, розбіжностей 0), відповідь на кожне зауваження | [audit_critic_content](04_ro_fr_bg/audit_critic_content.md), [spotcheck_numbers](04_ro_fr_bg/spotcheck_numbers.md), [fixes_after_audit](04_ro_fr_bg/fixes_after_audit.md) |

Після реорганізації теки перевірено, що скрипти запускаються з нових місць, а регенеровані xlsx і csv за числами збігаються з попередніми. Посилання в усіх `.md` перевіряє `python3 docs/check_links.py`.

## Проблеми з доступом до джерел

- Статті без повного тексту (рівень abstract або snippet) для України: [01_ukraine_review/PAYWALLED_DOI.md](01_ukraine_review/PAYWALLED_DOI.md), 61 DOI.
- Недоступні джерела для Румунії, Франції, Болгарії, з причиною за категоріями і датою повторної перевірки 2026-12-23: [04_ro_fr_bg/access_table.tsv](04_ro_fr_bg/access_table.tsv). Частину румунських і болгарських журналів середовище не відкриває (з'єднання скидається, захист від ботів, платний доступ), для 9 досліджень (8 французьких і 1 румунське) використано лише реферат; для болгарських усі 26 рядків прочитано за повним текстом.
- Джерела для перевірки SoilGrids і підручники з нормами N: що відкрилось і що ні, описано в [03_soilgrids/validation/sources_ua.md](03_soilgrids/validation/sources_ua.md) (список відхилених хостів: [blocked_hosts.txt](03_soilgrids/validation/blocked_hosts.txt)) і [docs/reference_notes/textbooks_norms_log.md](docs/reference_notes/textbooks_norms_log.md).

## Як відтворити

Потрібні Python 3, numpy, scipy, pandas, matplotlib, openpyxl, rasterio, shapely. Усі скрипти використовують шляхи відносно власного файлу, тому запускати можна з будь-якої теки.

```
python3 02_curves/fit_curves.py
python3 01_ukraine_review/build.py
python3 01_ukraine_review/audit/validate.py
python3 03_soilgrids/soilgrids_oblasts.py
python3 03_soilgrids/stats_metrics.py
python3 03_soilgrids/validation/compare_oblast.py
python3 03_soilgrids/validation/compare_sites.py
python3 04_ro_fr_bg/build_ro_fr_bg.py
python3 -I 04_ro_fr_bg/check_review_numbers.py
python3 docs/check_links.py
```

Повні тексти статей (`01_ukraine_review/work/txt`, `pdf`) у репозиторій не входять: їх відтворює `01_ukraine_review/fetch_fulltext.py` зі списків DOI (потрібна мережа). Растри SoilGrids лежать у `03_soilgrids/raw/`.
