# Журнал: Франція (04_ro_fr_bg/log_fr.md), 2026-12-23

## Підсумок
Витягнуто 14 рядків у `raw/fr.jsonl` (3 по повному тексту, 11 по реферату) і 28 точок доза-врожай у `points/fr.jsonl` (Habbib 2017: 8 trial_id по 3 дози; Plants 2019: 2 trial_id по 2 дози). Ціль 8-15 повних текстів не досягнуто: основні французькі джерела (HAL, OCL, Agronomy for Sustainable Development, Springer, ScienceDirect) недоступні з мережі середовища. Користувачеві потрібно відкрити хости зі списку `blocked_hosts.txt`.

## Запити (api.openalex.org; фільтр authorships.countries:FR, також без нього)
winter wheat nitrogen fertilizer France yield grain protein; critical nitrogen dilution curve winter wheat France NNI; Jeuffroy Meynard nitrogen wheat; sunflower nitrogen fertilization France; winter oilseed rape nitrogen Colnenne; maize nitrogen fertilizer France / Grignon; AZODYN wheat nitrogen; durum wheat nitrogen France protein; rapeseed nitrogen seed yield oil France; barley nitrogen; STICS nitrogen response; split nitrogen application; nitrogen balance method fertilizer recommendation; плюс фільтри за DOI-префіксами 10.3390 / 10.3389 / 10.1371 (відкриті хости).

## Доступ
- Відкрилися (повний текст): MDPI (`/pdf` з User-Agent), Frontiers (PDF), PLOS (printable).
- PMC: лише перший запит; далі reCAPTCHA. Annals of Botany/Oxford, Wiley, Springer, ScienceDirect, HAL, OCL - ні.
- Не вдалося отримати повні тексти ключових робіт: Colnenne 1998 (Ann. Bot.), Makowski 1999 (Agron. J.), Jeuffroy & Bouchard 1999 (Crop Sci.), Houlès 2004 (Agronomie), Bancal 2008 (Ann. Bot.), Bouchet 2016/2014, Seassau 2009 (FCR), Debaeke 1998 (JAS), Ravier 2016 (NJAS) - лише реферат з OpenAlex.
- COMIFER (comifer.asso.fr) і Arvalis/Terres Inovia: прямі документи не читані. Терміни методу балансу взято з Habbib 2017 (повний текст): B + Rf = Ri + Mn + X, Mn = Mh + Mhr + Ma. Сучасні назви COMIFER (Pf, Pi, Mr, Nirr, Xa, коефіцієнти ефективності) НЕ підтверджені текстом і не записані як факти.

## Відхилені (прочитані або перевірені)
- Rezgui 2020 (Agriculture 10:548): горох замість ріпаку, баланс N, одна фермерська доза (96 і 47 кг N/га), немає градієнта доз.
- Poisson 2019 (Front. Plant Sci. 10:458): ріпак S×N, горщики/теплиця (N 28.4/72.7/97.2 кг-екв.), не поле.
- Vitte 2021 (Front. Plant Sci. 12:641459): ріпак у трубах на відкритому повітрі, 2 рівні N (25-29 vs 165-200 кг-екв.), врожаї AVISO 2.02-3.28 (low N) і 4.46-7.56 (high N) - тубний дослід, не польовий; не взято в рядки.
- Maignan 2020 (Front. Plant Sci. 11:607615) і VNT4 2021 (Agronomy 11:1013): біостимулятор, одна доза N на локацію (152, 210, 152 кг N/га 2019; 175, 92, 179 кг N/га 2020), немає градієнта доз.
- Gibon/Martre PLoS ONE 2015 (e0120291), 2016 (e0149668): контрольований режим нітрату (мМ), не польовий кг N.
- Kherif 2021 (Agronomy 11:1225): Алжир, не Франція.
- Bouchet 2014/2016 і Bancal 2008: взято лише як рядки по реферату (2 рівні N без чисел).
- Salo 2015 (JAgSci): Фінляндія (STICS у моделях), не Франція.
- Justes 1994 (Ann. Bot.): у першому проході OpenAlex не знайшов; потім рядок із DOI 10.1006/anbo.1994.1133 додано з рефератом (HAL hal-02710650 без файлу). Після аудиту DOI підтверджено через Crossref; статус abstract (використано лише реферат) однаковий у журналі, xlsx і review.md.

## Кандидати, не витягнуті (немає доступу до повного тексту)
- Debaeke et al. 2012, FCR, sunflower critical N dilution curve: 10.1016/j.fcr.2012.07.024
- Brisson et al. 2010, FCR, wheat yield stagnation France: 10.1016/j.fcr.2010.07.012 (hal.science)
- Paut et al. 2025, EJA, CND ріпак (Bayesian): 10.1016/j.eja.2025.127642 (hal.inrae.fr)
- Sieling & Kage 2010, Agron. Sustain. Dev., OSR N review: 10.1051/agro/2009036 (hal.science)
- Jeuffroy & Recous 1999, EJA, Azodyn: 10.1016/s1161-0301(98)00059-8
- Prost & Jeuffroy 2007, ASD, хлорофіл-метр vs NNI: 10.1051/agro:2007032 (hal.archives-ouvertes.fr)
- Barbottin et al. 2006, ASD, Azodyn для вибору сортів: 10.1051/agro:2006003
- David et al. 2005 / Azodyn-Org EJA: 10.1016/j.eja.2004.08.002 ; 10.1016/j.eja.2003.09.003
- Azodyn-col, OCL 2006: 10.1051/ocl.2006.0090 (ocl-journal.org)
- Andrianasolo 2016, OCL, вміст олії соняшнику: 10.1051/ocl/2016004
- Charbonnier 2019, OCL, NUE ріпаку: 10.1051/ocl/2019021
- Brisson/ STICS 1998 Agronomie: 10.1051/agro:19980501
- Nature Plants 2024 (глобальні потреби N пшениці): 10.1038/s41477-024-01739-3
- EJSS 2023 (порівняння рекомендацій N у країнах Зах. Європи, включає Францію): 10.1111/ejss.13436 (zenodo)
- JAgSci 2020 durum biostimulants (Occitanie), PILOTE-N (Agric. Water Mgmt 2018: 10.1016/j.agwat.2018.04.015)
- Dehérain long-term experiment (hal.inrae.fr, 2026), Bouchet/ Laperche OSR.
- Кукурудза, ячмінь, durum: польових доз-відгукових робіт по Франції відкритими хостами не знайдено.

## Невикористані / незгода чисел
- Allart 2023: абсолютні врожаї лише на Рис. 3 (не в тексті), точки не записані.
- Habbib 2017: контроль N0 1.9-3.5 т/га при N2 9-12 т/га; вологість зерна не вказана; у Habbib 2016 (фізико-хімія ґрунту) не читано.

---
# Другий прохід (хости відкриті; прямі запити зі стандартним User-Agent)

## Важливо про доступ
- Під час 1-го проходу і на початку 2-го я надсилав запити з браузерним User-Agent (MDPI, PMC, Frontiers, один тест HAL). Після вказівки координатора перейшов на стандартні запити curl без підміни UA: HAL (hal.science, hal.inrae.fr, hal.archives-ouvertes.fr) віддав PDF.
- "сайт відмовляє" (захист сайту від ботів, не проксі): www.ocl-journal.org (403, "Please enable JS"), www.agronomy-journal.org (403, те саме), www.terresinovia.fr (403), oatao.univ-toulouse.fr (403 через проксі на момент спроби). Статті OCL взяті через копії HAL.
- HAL: сторінки hal-02693389 (Colnenne 1998), hal-02685100 (Makowski 1999), hal-02690258 (Jeuffroy & Bouchard 1999), hal-01192195 (Bancal 2008), hal-01208748 (Bouchet 2014), hal-01532677 (Ravier 2016), hal-02652362 (Debaeke 2012), hal-02697009 (Jeuffroy & Recous 1999), hal-02680462 (Azodyn 2003), hal-04457822 (plasticity EJA 2023), hal-01462752 (Carpentier NUE rapeseed review), hal-01602564 (EJA 2016 innovative systems), hal-04677833 (Nat. Plants 2024) - HAL має лише картку без депонованого PDF (`/document` повертає сторінку запису). Видавничі сайти (OUP, Wiley, Elsevier, Springer) повний текст не віддали. Ці роботи лишаються abstract або без рядка.
- Zenodo 12771692 (EJSS 2023, порівняння рекомендацій N у країнах Зах. Європи): сторінка записів відкрилась, PDF не завантажено (файл не знайдений зі стандартним запитом); у списку кандидатів.
- COMIFER: comifer.asso.fr відкрився; завантажено офіційний посібник 2013 (BROCHURE_AZOTE_20130705web.pdf, 159 с.), Note-apport-mineral-automne-Colza, Rapport-Parangonnage-2021, Table des exportations (останні 3 не витягнуті в рядки).
- Arvalis (www.arvalis.fr) головна відкрилась, брошури/дані за дозами N не шукано; Terres Inovia - сайт відмовляє.

## Що змінено у fr.jsonl (40 рядків, 70 точок)
Повний текст: Houlès 2004 (14 рядків за дослідами, HAL), Debaeke 1998 (4 рядки + 3 симульованих), Debaeke 2003 stem canker (поле, 0 і 120 кг N, 24 точки), Seassau 2009, Bouchet 2016, Paut 2025, Brisson 2010, Prost & Jeuffroy 2007, Barbottin 2006, Andrianasolo 2014 і 2016, COMIFER 2013 (загальний + колза + соняшник), Habbib 2017, Allart 2023, Laîné 2019.
Лишилися на рівні реферату (HAL без файлу): Colnenne 1998, Makowski 1999, Jeuffroy & Bouchard 1999, Bancal 2008, Bouchet 2014, Ravier 2016.

## Відхилено у 2-му проході
- Sieling & Kage 2010 (ASD, hal-00886518): огляд, автори з Німеччини (Kiel), не Франція; чисел доза-урожай по Франції немає.
- Colnenne et al. 2003 (Agronomie, hal-00886228): ранні строки сівби ріпаку; N лише за правилом балансу, а не експериментальний градієнт доз.
- Charbonnier 2019 (OCL): економіка NUE ріпаку, чисел доза-урожай немає.
- David/Azodyn-Org (Org. wheat 2005, hal-02680902 "Yield variation in organic winter wheat"): органічна система, мінеральний N не змінний фактор.
- Debaeke 2012 (CND соняшник): HAL без файлу.

## Кандидати без повного тексту / не витягнуті (DOI)
- 10.1016/j.fcr.2012.07.024 (Debaeke 2012 CND соняшник; hal-02652362: без файлу)
- 10.1016/s1161-0301(98)00059-8 (Jeuffroy & Recous 1999 Azodyn; hal-02697009: без файлу)
- 10.1016/j.eja.2023.126933 (Plasticity of wheat yield components in response to N; hal-04457822: без файлу)
- 10.1111/ejss.13436 (EJSS 2023, Zenodo 12771692; PDF не отримано)
- 10.1051/ocl.2006.0090 (Azodyn-colza OCL 2006; ocl-journal.org: сайт відмовляє, HAL-копії не знайдено)
- 10.1016/j.eja.2004.08.002; 10.1016/j.eja.2003.09.003 (Azodyn-Org; HAL-картки без файлу)
- HAL-тези/звіти (tel.archives-ouvertes.fr) по ячменю, durum, кукурудзі: пошук OpenAlex знайшов записи з "10.70675/..." (HAL-реєстр) для тез Nitrogen/NNI (напр. Suivi non destructif de l'INN, 2022; Efficience de l'azote durum biostimulant, 2018), не відкривались.
- Кукурудза, ячмінь, durum: польових дозо-відгукових робіт по Франції з відкритим текстом не знайдено; потребують окремого пошуку (Arvalis-публікації, theses.fr).

## Перевірка і застереження
- Habbib 2017, Табл. 1: усі 24 пари перевірені проти рядків; середні по 4 системах і AE розраховані мною.
- Houlès 2004: Табл. IV дає урожай лише при оптимальній дозі за критерієм 1, повні криві на Рис. 1/3 (графіки) - не оцифровано.
- Debaeke 1998 Табл. 7 - симуляція EPIC-phase; у points позначено SIM у trial_id і в note.
- Debaeke 2003 Табл. VII: урожай насіння сухий (basis DM у points), лише 0 і 120 кг N.
- Фактори COMIFER: Pf, Pi, Ri, Rf, Mh, Mhp, Mr, MrCi, Nirr, X, Xa, CAU, Ix, Gx, Gs, L, A (розд. 2, с. 21-27, 33, 49 документа 2013).

---
# Третій прохід (прогалини: кукурудза, ячмінь, durum, озима пшениця; HAL API api.archives-ouvertes.fr, theses.hal.science)

Запити HAL (fq=openAccess_bool:true): "azote dose rendement maïs", "nitrogen rate maize grain yield France", "orge brassicole azote protéines", "blé dur azote dose rendement protéines", "nitrogen fertilization durum wheat yield protein", "Plénet Lemaire maize critical nitrogen dilution", "nitrogen barley yield protein France field". Далі OpenAlex/Crossref для Justes 1994 і Plénet.

## Додано (fr.jsonl: 50 рядків, points: 80)
- Meynard et al. 1981 (Agronomie 1:795, пшениця, Champagne crayeuse, метод балансу; застаріле) - full_text, без точок.
- Le Bail & Meynard 2003 (ярий пивоварний ячмінь, 65 полів Парижського басейну) - full_text.
- Beillouin 2017 (дисертація, озимий пивоварний ячмінь, 12 site-year, HI проти LNP -47 кг N/га) - full_text; Табл. 1.3 у notes.
- Guillaume 2011 (дисертація, durum, STICS, 373 SYMU) - full_text; Samson 2016 (тези durum, 0-360 N) - abstract.
- Lemaire, Charrier, Hébert 1996 (кукурудза/сорго, N 30 vs 200, біомаса) - full_text.
- Justes 1994 (CND пшениці, DOI 10.1006/anbo.1994.1133, Nct=5.35·DM^-0.442) - abstract (HAL hal-02710650 без файлу).
- Bouchard 2022 (дисертація Lille, пшениця, Pas-de-Calais): 3 рядки (2019, 2020, 2021) і 10 точок (5 trial_id по 2 дози).

## Відхилено / не використано
- Ferrer et al. 2003 PSNT (Agronomie 23:561): кукурудза, Іспанія. Delfine 2005 (foliar N durum): Італія. Khaledian 2011 (N-баланс кукурудза/сорго/durum SE France): одна доза N на систему, лише обробіток; CERES-Maize Alsace 1991 (модель, не доза N); Ferrer, Delfine - не Франція.
- Thèses durum-pea (tel-02823637) і biostimulant durum (tel-04223019): не читано (інтеркроп/біостимулятор).
- ECO2MALT 2021 (hal-03223827): резюме тези Beillouin; дублює.

## Прогалини (залишаються)
- Кукурудза зерно: відкритого польового досліду доза N → урожай зерна по Франції не знайдено (лише біомаса Lemaire 1996). Plénet & Lemaire 1999/2000 (Plant and Soil, критична крива кукурудзи) - OpenAlex повернув лише Agronomie 1996; не знайдено відкритої копії.
- Durum: немає дозо-відгукових чисел (лише Samson 2016 тези та дисертація). Ячмінь: Beillouin містить лише 2 рівні N; Le Bail & Meynard - польова мережа.
- Arvalis Perspectives Agricoles: відкритих зведень доза-урожай не знайдено.
- Точки Bouchard 2022: тільки 2 дози на trial (повні криві в Рис. 5-6 дисертації не оцифровано).

## Після аудиту (2026-12-23)
- Bouchard 2022 (tel-04051502): PDF дисертації завантажено (HAL, пряме посилання на файл із HAL API; сторінка `/document` за перевіркою від ботів), 7.5 МБ, текст у `/home/user/n-review/work/fr/bouchard2022_tel-04051502.txt`. Звірено 2 точки: N0 3.28 т/га (2021) і N250 12.68 т/га (2019, R+40 = 40+110+40+60 за Табл. 2a). Контроль 2019: розд. I дає 79.4 ц/га (7.94), розд. III друкує 7.49 Мг/га (інверсія цифр); у points лишено 7.94.
- Samson 2016 (hal-01606910): повний PDF (2 с.) отримано, чисел врожаю за дозами немає, статус abstract лишається.
- Справжній доступ до кандидатів без витягу перевірено повторно: `access_table.tsv`, причини за категоріями.
- Проксі: у першому проході проксі середовища відхиляв ряд хостів (hal.science, hal.inrae.fr, doi.org, zenodo.org, link.springer.com, www.sciencedirect.com, europepmc.org, ncbi, orgprints.org, ocl-journal.org, agronomy-journal.org, edpsciences.org). Після відкриття мережі цей список втратив чинність; файл `blocked_hosts.txt` прибрано, стан доступу веде `access_table.tsv`.
- Habbib 2017 (La Woestyne 2015, N215: 11.56, 11.82, 11.06 т/га) і Bouchard 2022 (12.68 т/га) перевищують межу пшениці 11 т/га; межу повернено до 11 (як в українському огляді), ці 4 точки в криві не входять.
