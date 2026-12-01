# Shoptet → MRP K/S konverter

Webová aplikácia, ktorá prevedie export vydaných faktúr zo Shoptetu do importného formátu **MRP K/S XML 2.0** (agenda Faktúry vydané). Klient tak nemusí faktúry v MRP vytvárať ručne.

Developed by NETMALL s.r.o.

## Ako to používa klient

1. V Shoptete: **Doklady → Faktúry** → vyberie obdobie → **Export** (CSV alebo XLSX).
2. Otvorí konverter na subdoméne a súbor doň pretiahne.
3. Skontroluje sumy a upozornenia pri jednotlivých faktúrach.
4. Klikne **Stiahnuť XML pre MRP**.
5. V MRP K/S v agende **Faktúry vydané** spustí import z XML MRP-K/S verzie 2.0.

Podporované vstupy: Shoptet CSV, Shoptet XLSX, Shoptet XML pre Pohodu (Stormware). Odporúčaný je CSV/XLSX – XML pre Pohodu skracuje názvy produktov a nemá e-mail ani telefón zákazníka.

## Bezpečnosť a súkromie

Aplikácia je čisto statická. Súbory sa spracúvajú **len v prehliadači** používateľa – nič sa neodosiela na server, nič sa neukladá okrem nastavení prevodu (localStorage v prehliadači). CSP hlavička zakazuje akékoľvek sieťové spojenia zo stránky (`connect-src 'none'`).

## Štruktúra

```
index.html              stránka
src/core.js             jadro prevodu (bez závislosti na DOM okrem DOMParser vstupu)
src/app.js              UI – nahrávanie súborov, tabuľka, nastavenia, stiahnutie
src/styles.css          vzhľad
src/vendor/             SheetJS 0.20.3 (čítanie XLSX), načítava sa len pri XLSX
tests/                  testy prevodu na vzorových exportoch
_headers, vercel.json, .htaccess   bezpečnostné hlavičky pre rôzne hostingy
```

## Vývoj

```bash
npm install
npm test          # testy prevodu (node --test)
npm start         # lokálny server na http://localhost:4173
```

## Nasadenie na subdoménu

Build nie je potrebný – nasadzuje sa priečinok tak, ako je.

- **Cloudflare Pages / Netlify / Vercel**: pripojiť GitHub repozitár, build command prázdny, output directory `/`. Hlavičky sa načítajú z `_headers` resp. `vercel.json`. V nastaveniach projektu pridať vlastnú doménu (napr. `mrp.klient.sk`) a u registrátora vytvoriť CNAME záznam podľa pokynov hostingu.
- **Klasický webhosting (Apache)**: nahrať `index.html`, `favicon.svg`, `robots.txt`, `.htaccess` a priečinok `src/` do koreňa subdomény. Priečinky `tests/` a `node_modules/` nenahrávať.

Ak má aplikáciu používať len klient, odporúčame prístup chrániť (Cloudflare Access, heslo na úrovni hostingu alebo `.htpasswd`).

## Nastavenia prevodu (nastavujú sa v aplikácii, pamätajú sa v prehliadači)

| Nastavenie | Predvolené | Poznámka |
|---|---|---|
| Kód typu DPH – tuzemsko | `10` | SK verzia MRP: 10 = tuzemské uskutočnené plnenie podľa dokumentácie MRP (CZ verzia: 41 – MRP klienta ho odmietol). Čaká na potvrdenie importom. |
| Kód typu DPH – dodanie do EÚ / OSS | prázdne | Doplniť z číselníka Typy DPH v MRP klienta. |
| Číslovanie | číslo zo Shoptetu | `DocumentNumber` má v MRP max. 10 znakov. Alternatíva: MRP pridelí číslo z radu. |
| Zaokrúhlenie | 0,05 € pri hotovosti | Pri XML pre Pohodu sa berie zo Shoptetu. |
| Prepočet v MRP | neprepočítavať | Sumy sa prenášajú presne zo Shoptetu. |
| Formy úhrady | hotovosť, dobierka, prevodom, kartou | Musia sedieť so zoznamom v MRP (max. 10 znakov). |
| Krajiny v CSV | `151=SK` | Shoptet CSV má krajinu ako číslo; ďalšie doplniť podľa potreby. |

## Formát MRP

Oficiálna dokumentácia: <https://faq.mrp.cz/faqcz/obrazky/jkimage/mrpks_xml_2_0_doc_fv.txt>
Vzorový súbor: <http://faq.mrp.cz/faqcz/obrazky/jkimage/mrpks_invoices_2_0.XML>
