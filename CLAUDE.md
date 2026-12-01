# CLAUDE.md – Shoptet → MRP K/S konverter

Statická webová aplikácia (bez backendu, bez buildu) pre klienta NETMALL s.r.o. Prevádza export vydaných faktúr zo Shoptetu do importného XML pre účtovný systém MRP K/S 6.97 (slovenská verzia, Firebird server). Komunikácia s používateľom je po slovensky; UI texty sú po slovensky.

## Príkazy
- `npm test` – testy prevodu (node:test) na vzorových exportoch v `tests/fixtures/`. Spúšťať po každej zmene `src/core.js`.
- `npm start` – lokálny server na porte 4173.

## Architektúra
- `src/core.js` – celé jadro: parsovanie vstupov → spoločný model faktúry → `prepare()` (výpočty, kontroly, upozornenia) → `invoiceXml()`/`build()`. Funguje v prehliadači aj v Node (`module.exports`).
- `src/app.js` – UI. Hodnoty zo súborov vkladať do HTML len cez `escH()` alebo `textContent`.
- `src/vendor/xlsx.full.min.js` – SheetJS 0.20.3 (z cdn.sheetjs.com, nie 0.18.5 z npm – tá má známu zraniteľnosť). Načítava sa lenivo.
- Žiadne externé skripty ani sieťové volania – CSP v `_headers`/`vercel.json`/`.htaccess` má `script-src 'self'` a `connect-src 'none'`. Nezavádzať analytiku ani CDN skripty bez zmeny CSP.

## Vstupy
- **Shoptet CSV/XLSX** (odporúčané): jeden riadok = jedna položka, zoskupuje sa podľa `invoiceCode`. Čísla s desatinnou čiarkou. `itemTypeId`: 1 produkt, 4 doprava, 5 platba. Krajina je číselné `billCountryId` (151 = SK), mapuje sa v nastaveniach.
- **Shoptet XML pre Pohodu**: `rateVAT` high/low/third = 23/19/5 %. Názvy položiek sú skrátené, chýba e-mail a telefón. `priceHighSum` atď. sú sumy S DPH. Zaokrúhlenie je v `invoiceSummary/homeCurrency/round/priceRound`.

## Formát MRP K/S XML 2.0 – overené fakty
- Koreň `<MRPKSData version="2.0" countryCode="SK" currencyCode="EUR">`, potom `<IssuedInvoices><Invoice>…`.
- Dátumy `YYYY-MM-DD`, boolean `T`/`F`, desatinná bodka. Databáza je Windows-1250 – `clean()` nahrádza nepodporované znaky.
- **TaxCode pre SK verziu = 10** (tuzemské uskutočnené plnenie). Kód 41 platí len pre CZ verziu – MRP klienta ho odmietol hláškou „Typ DPH u tohoto dokladu musí byť uskutočnené plnenie. (41)“.
- SK má 3 sadzby (23/19/5 %). Hlavička má len Base/Reduced polia → 19 % a 5 % sa sčítajú do Reduced; preto vždy posielame `SumValues` s riadkom pre každú sadzbu (TaxType 1 = základná, 2 = znížená, 3 = oslobodená).
- `ImportParams/ReCalcTotals` = 1 (neprepočítavať) – sumy sú presne zo Shoptetu.
- Položky: `UnitPrice` a `TaxAmount` sú bez DPH na jednotku so 6 desatinnými miestami (počítané z riadkového súčtu / množstvo, aby súčin sedel na cent).
- Dobropis: `DocType` = `D` (záporná suma alebo creditNotice v Pohoda XML).
- Dĺžky polí: DocumentNumber 10, Name 50, Street/City 30, Description 100, PaymentMeansCode 10.

## Otvorené body
- Kódy DPH pre dodanie tovaru do EÚ a OSS – doplniť od účtovníčky klienta.
- Mapovanie ďalších `billCountryId` zo Shoptetu (CZ, HU, PL…) – doplniť, keď prídu zahraničné objednávky.
- Cudzie meny nie sú podporované (upozornenie v UI).
- Pri každej novej chybe z MRP importu pridať test do `tests/convert.test.js`.
