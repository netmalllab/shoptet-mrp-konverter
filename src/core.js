/* Shoptet -> MRP K/S XML 2.0 (Faktúry vydané) – jadro prevodu. Developed by NETMALL s.r.o. */
var MRPCore = (function () {
  'use strict';

  var EU = ['AT','BE','BG','CY','CZ','DE','DK','EE','ES','FI','FR','GR','HR','HU','IE','IT','LT','LU','LV','MT','NL','PL','PT','RO','SE','SI','SK'];

  var DEFAULTS = {
    homeCountry: 'SK',
    currency: 'EUR',
    numbering: 'shoptet',          // 'shoptet' = číslo faktúry zo Shoptetu, 'mrp' = MRP pridelí číslo z radu
    prefix: '',                    // DocumentNumberPrefix (číselný rad v MRP) pri numbering = 'mrp'
    taxCode: '10',                 // kód typu DPH v MRP – SK verzia: 10 = tuzemské uskutočnené plnenie (CZ verzia: 41)
    taxCodeEU: '',                 // kód pre dodanie tovaru do EÚ (oslobodené) – ak prázdne, použije sa taxCode
    taxCodeOSS: '',                // kód pre OSS – ak prázdne, použije sa taxCode
    costCentre: '',
    rounding: 'cash',              // 'none' | 'cash' (na 0,05 pri hotovosti) | 'always'
    skipZeroLines: true,
    codeInDescription: false,
    recalc: '1',                   // ImportParams/ReCalcTotals: 0 profil, 1 neprepočítavať, 2 prepočítať
    countryIds: '151=SK',          // mapovanie billCountryId zo Shoptet CSV na kód krajiny
    payMap: 'hotov=hotovosť\ndobier=dobierka\nprevod=prevodom\nkart=kartou\ngopay=kartou\ncomgate=kartou',
    shipMap: '',
    pohodaRates: 'high=23\nlow=19\nthird=5\nnone=0'
  };

  /* ---------- pomocné ---------- */
  function num(v) {
    if (v === null || v === undefined) return 0;
    if (typeof v === 'number') return v;
    var s = String(v).trim().replace(/\s/g, '').replace(',', '.');
    var n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  }
  function r2(n) { return Math.round((n + (n >= 0 ? 1e-9 : -1e-9)) * 100) / 100; }
  function f(n, d) { var x = Number(n); if (Math.abs(x) < Math.pow(10, -d) / 2) x = 0; return x.toFixed(d); }
  function str(v) { return v === null || v === undefined ? '' : String(v).trim(); }
  function isoDate(v) {
    var s = str(v);
    if (!s) return '';
    var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[1] + '-' + m[2] + '-' + m[3];
    m = s.match(/^(\d{1,2})\.\s*(\d{1,2})\.\s*(\d{4})/);
    if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    return '';
  }
  function parseMap(text) {
    var out = [];
    String(text || '').split(/\r?\n/).forEach(function (line) {
      var i = line.indexOf('=');
      if (i > 0) out.push([line.slice(0, i).trim(), line.slice(i + 1).trim()]);
    });
    return out;
  }
  function lookup(map, name) {
    var n = String(name || '').toLowerCase();
    for (var i = 0; i < map.length; i++) if (map[i][0] && n.indexOf(map[i][0].toLowerCase()) >= 0) return map[i][1];
    return '';
  }

  /* znaky mimo Windows-1250 MRP neuloží */
  var CP1250 = null;
  function cp1250Set() {
    if (CP1250) return CP1250;
    CP1250 = {};
    try {
      var b = new Uint8Array(256); for (var i = 0; i < 256; i++) b[i] = i;
      var s = new TextDecoder('windows-1250').decode(b);
      for (var j = 0; j < s.length; j++) CP1250[s[j]] = 1;
    } catch (e) { CP1250 = null; }
    return CP1250;
  }
  function clean(s, warn) {
    s = String(s || '');
    var set = cp1250Set();
    if (!set) return s;
    var out = '', bad = false;
    for (var i = 0; i < s.length; i++) {
      var ch = s[i];
      if (set[ch] || ch === '\n' || ch === '\t') { out += ch; continue; }
      var base = ch.normalize('NFD').replace(/[̀-ͯ]/g, '');
      if (base && set[base]) out += base;
      else if (/[‘’]/.test(ch)) out += "'";
      else if (/[“”„]/.test(ch)) out += '"';
      else if (/[–—]/.test(ch)) out += '-';
      else { out += '?'; bad = true; }
    }
    if (bad && warn) warn('Text obsahuje znaky, ktoré MRP (Windows-1250) nepodporuje – nahradené „?“.');
    return out;
  }
  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  /* ---------- vstup: Shoptet CSV / XLSX ---------- */
  function parseCSV(text) {
    text = String(text).replace(/^﻿/, '');
    var rows = [], row = [], field = '', q = false;
    var delim = (text.split('\n')[0].split(';').length >= text.split('\n')[0].split(',').length) ? ';' : ',';
    for (var i = 0; i < text.length; i++) {
      var c = text[i];
      if (q) {
        if (c === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; }
        else field += c;
      } else if (c === '"') q = true;
      else if (c === delim) { row.push(field); field = ''; }
      else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(field); field = '';
        if (row.length > 1 || row[0] !== '') rows.push(row);
        row = [];
      } else field += c;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    if (!rows.length) return [];
    var head = rows[0].map(function (h) { return h.trim(); });
    return rows.slice(1).map(function (r) {
      var o = {}; head.forEach(function (h, k) { if (h) o[h] = r[k] === undefined ? '' : r[k]; }); return o;
    });
  }

  function fromShoptetRows(rows, opt) {
    if (!rows.length || !('invoiceCode' in rows[0])) throw new Error('Súbor nevyzerá ako export faktúr zo Shoptetu (chýba stĺpec invoiceCode).');
    var countryMap = {};
    parseMap(opt.countryIds).forEach(function (p) { countryMap[p[0]] = p[1].toUpperCase(); });
    var byCode = {}, order = [];
    rows.forEach(function (r) {
      var code = str(r.invoiceCode);
      if (!code) return;
      var inv = byCode[code];
      if (!inv) {
        var cid = str(r.billCountryId), did = str(r.deliveryCountryId);
        inv = byCode[code] = {
          number: code, src: 'Shoptet CSV/XLSX',
          taxMode: str(r.taxMode).toUpperCase(),
          varSym: str(r.varSymbol), constSym: str(r.constSymbol), specSym: str(r.specSymbol),
          orderNo: str(r.orderCode),
          date: isoDate(r.date), dueDate: isoDate(r.dueDate), taxDate: isoDate(r.taxDate) || isoDate(r.date),
          currency: opt.currency,
          payName: '', shipName: '', payType: '',
          note: str(r.remark),
          rounding: null,
          buyer: {
            company: str(r.billCompany), person: str(r.billFullName),
            street: (str(r.billStreet) + ' ' + str(r.billHouseNumber)).trim(),
            city: str(r.billCity), zip: str(r.billZip),
            countryRaw: cid, country: countryMap[cid] || '',
            ico: str(r.companyId), dic: str(r.identificationNumber), icdph: str(r.vatId),
            email: str(r.customerEmail), phone: str(r.customerPhone)
          },
          delivery: null, items: []
        };
        if (str(r.addressesEqual) === '0' && (str(r.deliveryStreet) || str(r.deliveryCity))) {
          inv.delivery = {
            company: str(r.deliveryCompany), person: str(r.deliveryFullName),
            street: (str(r.deliveryStreet) + ' ' + str(r.deliveryHouseNumber)).trim(),
            city: str(r.deliveryCity), zip: str(r.deliveryZip),
            countryRaw: did, country: countryMap[did] || '', ico: '', dic: '', icdph: '', email: '', phone: ''
          };
        }
        order.push(code);
      }
      var type = str(r.itemTypeId);
      var name = str(r.itemName) + (str(r.itemVariantName) ? ' ' + str(r.itemVariantName) : '');
      if (type === '4') inv.shipName = name;
      if (type === '5') inv.payName = name;
      var base = num(r.itemTotalPriceWithoutVat), withVat = num(r.itemTotalPriceWithVat);
      inv.items.push({
        code: str(r.itemCode), name: name, qty: num(r.itemAmount) || 1, unit: str(r.itemUnit),
        rate: num(r.itemVatRate), base: r2(base), vat: r2(withVat - base), type: type
      });
    });
    return order.map(function (c) { return byCode[c]; });
  }

  /* ---------- vstup: Shoptet export pre Pohodu (Stormware XML) ---------- */
  function kids(el, local) {
    var out = [];
    if (!el) return out;
    for (var n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && (n.localName || n.nodeName.split(':').pop()) === local) out.push(n);
    return out;
  }
  function kid(el, path) {
    var parts = path.split('/'), cur = el;
    for (var i = 0; i < parts.length && cur; i++) cur = kids(cur, parts[i])[0];
    return cur || null;
  }
  function txt(el, path) { var k = kid(el, path); return k ? str(k.textContent) : ''; }

  function fromPohoda(doc, opt) {
    var rates = {}; parseMap(opt.pohodaRates).forEach(function (p) { rates[p[0]] = num(p[1]); });
    var all = doc.getElementsByTagName('*'), invs = [];
    for (var i = 0; i < all.length; i++) if ((all[i].localName || all[i].nodeName.split(':').pop()) === 'invoice') invs.push(all[i]);
    if (!invs.length) throw new Error('V XML sa nenašli žiadne faktúry (inv:invoice).');
    var payNames = { cash: 'hotovosť', draft: 'prevodom', delivery: 'dobierka', creditcard: 'kartou', advance: 'záloha', postal: 'poštovou poukážkou', compensation: 'zápočet', cheque: 'šek' };
    return invs.map(function (el) {
      var h = kid(el, 'invoiceHeader');
      var pa = kid(h, 'partnerIdentity/address');
      var sa = kid(h, 'partnerIdentity/shipToAddress');
      var type = txt(h, 'invoiceType');
      var payType = txt(h, 'paymentType/paymentType');
      var inv = {
        number: txt(h, 'number/numberRequested'), src: 'Pohoda XML',
        taxMode: '', credit: /credit/i.test(type),
        varSym: txt(h, 'symVar'), constSym: txt(h, 'symConst'), specSym: txt(h, 'symSpec'),
        orderNo: txt(h, 'numberOrder'),
        date: isoDate(txt(h, 'date')), dueDate: isoDate(txt(h, 'dateDue')), taxDate: isoDate(txt(h, 'dateTax')) || isoDate(txt(h, 'date')),
        currency: opt.currency,
        payName: payNames[payType] || payType, payType: payType,
        shipName: txt(h, 'carrier/ids'),
        note: txt(h, 'note'),
        rounding: null,
        buyer: {
          company: txt(pa, 'company'), person: txt(pa, 'name'),
          street: txt(pa, 'street'), city: txt(pa, 'city'), zip: txt(pa, 'zip'),
          countryRaw: txt(pa, 'country/ids'), country: txt(pa, 'country/ids').toUpperCase(),
          ico: txt(pa, 'ico'), dic: txt(pa, 'dic'), icdph: txt(pa, 'icDph'),
          email: txt(pa, 'email'), phone: txt(pa, 'phone') || txt(pa, 'mobilPhone')
        },
        delivery: null, items: []
      };
      if (sa && (txt(sa, 'street') || txt(sa, 'city'))) {
        inv.delivery = { company: txt(sa, 'company'), person: txt(sa, 'name'), street: txt(sa, 'street'), city: txt(sa, 'city'), zip: txt(sa, 'zip'),
          countryRaw: txt(sa, 'country/ids'), country: txt(sa, 'country/ids').toUpperCase(), ico: '', dic: '', icdph: '', email: '', phone: '' };
      }
      if (kid(el, 'invoiceDetail/invoiceItem/foreignCurrency') || kid(el, 'invoiceSummary/foreignCurrency')) inv.foreign = true;
      kids(kid(el, 'invoiceDetail'), 'invoiceItem').forEach(function (it) {
        var rv = txt(it, 'rateVAT');
        var rate = txt(it, 'percentVAT') ? num(txt(it, 'percentVAT')) : (rv in rates ? rates[rv] : 0);
        var code = txt(it, 'code');
        inv.items.push({
          code: code, name: txt(it, 'text'), qty: num(txt(it, 'quantity')) || 1, unit: txt(it, 'unit'),
          rate: rate, base: r2(num(txt(it, 'homeCurrency/price'))), vat: r2(num(txt(it, 'homeCurrency/priceVAT'))),
          type: /^SHIPPING/i.test(code) ? '4' : /^BILLING/i.test(code) ? '5' : '1'
        });
      });
      var rnd = kid(el, 'invoiceSummary/homeCurrency/round/priceRound');
      if (rnd) inv.rounding = r2(num(rnd.textContent));
      var sums = kid(el, 'invoiceSummary/homeCurrency');
      if (sums) inv.check = { high: num(txt(sums, 'priceHighSum')), low: num(txt(sums, 'priceLowSum')), third: num(txt(sums, 'price3Sum')), none: num(txt(sums, 'priceNone')) };
      return inv;
    });
  }

  /* ---------- výpočet a XML pre MRP ---------- */
  function prepare(inv, opt) {
    var w = [];
    function warn(m) { if (w.indexOf(m) < 0) w.push(m); }
    var home = opt.homeCountry.toUpperCase();
    var b = inv.buyer;
    if (!b.country) {
      var pref = (b.icdph || '').slice(0, 2).toUpperCase().replace('EL', 'GR');
      if (/^[A-Z]{2}$/.test(pref)) b.country = pref;
      else { b.country = home; if (b.countryRaw && b.countryRaw !== home) warn('Neznáma krajina odberateľa (ID ' + b.countryRaw + ') – použitá ' + home + '. Doplňte mapovanie krajín v nastaveniach.'); }
    }
    if (inv.delivery && !inv.delivery.country) inv.delivery.country = b.country;
    if (inv.foreign) warn('Faktúra je v cudzej mene – konverter zatiaľ prenáša len sumy v domácej mene, skontrolujte.');

    var items = inv.items.filter(function (it) { return !(opt.skipZeroLines && it.base === 0 && it.vat === 0); });
    var rates = {}, total = 0;
    items.forEach(function (it) {
      var k = String(it.rate);
      rates[k] = rates[k] || { rate: it.rate, base: 0, vat: 0 };
      rates[k].base = r2(rates[k].base + it.base);
      rates[k].vat = r2(rates[k].vat + it.vat);
      total = r2(total + it.base + it.vat);
      if (it.rate !== 0 && it.base !== 0) {
        var exp = r2(it.base * it.rate / 100);
        if (Math.abs(exp - it.vat) > 0.02 + Math.abs(it.qty) * 0.006) warn('Položka „' + it.name.slice(0, 40) + '“: DPH nesedí so sadzbou ' + it.rate + ' %.');
      }
    });
    var list = Object.keys(rates).map(function (k) { return rates[k]; }).sort(function (a, b) { return b.rate - a.rate; });
    var positive = list.filter(function (x) { return x.rate > 0; });
    var maxRate = positive.length ? positive[0].rate : 0;
    var baseR = positive.filter(function (x) { return x.rate === maxRate; });
    var redR = positive.filter(function (x) { return x.rate !== maxRate; });
    // ak je jediná kladná sadzba nižšia ako štandardná (23 %), patrí medzi znížené
    if (home === 'SK' && maxRate > 0 && maxRate < 23) { redR = positive; baseR = []; }
    function sum(arr, key) { return r2(arr.reduce(function (s, x) { return s + x[key]; }, 0)); }

    var rounding = 0, rounded = total;
    if (inv.rounding !== null && inv.rounding !== undefined) { rounding = inv.rounding; rounded = r2(total + rounding); }
    else if (opt.rounding === 'always' || (opt.rounding === 'cash' && /hotov|cash/i.test(inv.payName + ' ' + inv.payType))) {
      rounded = r2(Math.round(total * 20) / 20); rounding = r2(rounded - total);
    }

    var credit = inv.credit || total < 0;
    var foreignEU = b.country !== home && EU.indexOf(b.country) >= 0;
    var regime = 0, recap = '', taxCode = opt.taxCode;
    if (inv.taxMode === 'OSS') { regime = 2; taxCode = opt.taxCodeOSS || opt.taxCode; warn('OSS faktúra (' + b.country + ') – overte kód DPH a režim v MRP.'); }
    else if (foreignEU && b.icdph && maxRate === 0) { recap = '0'; taxCode = opt.taxCodeEU || opt.taxCode; if (!opt.taxCodeEU) warn('Dodanie tovaru do EÚ bez DPH – nastavte kód DPH pre EÚ v nastaveniach.'); }
    else if (foreignEU && maxRate === 0) warn('Zahraničný odberateľ s 0 % DPH bez IČ DPH – skontrolujte.');
    if (inv.taxMode && ['ORDINARY', 'OSS', ''].indexOf(inv.taxMode) < 0) warn('Režim dane „' + inv.taxMode + '“ – skontrolujte nastavenie DPH v MRP.');

    if (opt.numbering === 'shoptet' && inv.number.length > 10) warn('Číslo faktúry má viac ako 10 znakov – MRP ho skráti; prepnite číslovanie na „MRP pridelí číslo“.');
    if (inv.check) {
      var c = inv.check;
      if (Math.abs(r2(c.high + c.low + c.third + c.none) - total) > 0.02) warn('Súčet položiek nesedí so súhrnom v XML zo Shoptetu – skontrolujte.');
    }
    return { inv: inv, items: items, rates: list, baseR: baseR, redR: redR, sum: sum, total: total, rounded: rounded, rounding: rounding,
      credit: credit, regime: regime, recap: recap, taxCode: taxCode, warnings: w, warn: warn };
  }

  function addressXml(tag, a, warn, ind) {
    var L = [];
    function el(name, v, max) {
      v = clean(str(v), warn);
      if (!v) return;
      if (max && v.length > max) { warn('Údaj „' + name + '“ je dlhší ako ' + max + ' znakov – skrátený.'); v = v.slice(0, max); }
      L.push(ind + '  <' + name + '>' + esc(v) + '</' + name + '>');
    }
    var natural = !a.ico;
    var name = a.company || a.person;
    el('CompanyId', a.ico, 12);
    el('Name', name, 50);
    if (a.company && a.person) el('CustomerName', a.person, 30);
    el('Street', a.street, 30);
    el('City', a.city, 30);
    el('CountryCode', a.country, 2);
    el('ZipCode', a.zip, 15);
    el('VatNumber', a.dic, 17);
    el('VatNumberSK', a.icdph, 14);
    el('Phone', a.phone, 30);
    el('Email', a.email, 256);
    L.push(ind + '  <NaturalPerson>' + (natural ? 'T' : 'F') + '</NaturalPerson>');
    return ind + '<' + tag + '>\n' + L.join('\n') + '\n' + ind + '</' + tag + '>';
  }

  function invoiceXml(p, opt) {
    var inv = p.inv, L = [], I = '    ', warn = p.warn;
    function el(name, v, max) {
      v = clean(str(v), warn);
      if (v === '') return;
      if (max && v.length > max) { warn('Údaj „' + name + '“ je dlhší ako ' + max + ' znakov – skrátený.'); v = v.slice(0, max); }
      L.push(I + '  <' + name + '>' + esc(v) + '</' + name + '>');
    }
    if (opt.numbering === 'shoptet') el('DocumentNumber', inv.number, 10);
    el('IssueDate', inv.date);
    el('CurrencyCode', inv.currency, 3);
    el('ValuesWithTax', 'F');
    el('TaxCode', p.taxCode);
    if (p.credit) el('DocType', 'D');
    el('ZeroTaxRateAmount', f(p.sum(p.rates.filter(function (x) { return x.rate === 0; }), 'base'), 2));
    el('ReducedTaxRateAmount', f(p.sum(p.redR, 'base'), 2));
    el('BaseTaxRateAmount', f(p.sum(p.baseR, 'base'), 2));
    el('RoundingAmount', f(p.rounding, 2));
    el('ReducedTaxRateTax', f(p.sum(p.redR, 'vat'), 2));
    el('BaseTaxRateTax', f(p.sum(p.baseR, 'vat'), 2));
    el('TotalWithTaxCurr', '0.00');
    el('TaxPointDate', inv.taxDate);
    el('DeliveryDate', inv.taxDate);
    if (opt.numbering === 'mrp') el('OriginalDocumentNumber', inv.number, 50);
    if (opt.costCentre) el('CostCentre', opt.costCentre, 6);
    el('VatRegime', String(p.regime));
    el('VatCountry', p.regime === 2 ? inv.buyer.country : opt.homeCountry.toUpperCase(), 2);
    if (p.regime === 2 && inv.buyer.icdph) el('VatNumber', inv.buyer.icdph, 17);
    el('EURExchangeRate', '1.000000');
    el('EURExchangeRateAmount', '1.000000');
    var note = 'Import zo Shoptetu' + (inv.orderNo ? ', objednávka ' + inv.orderNo : '') + (inv.note ? '\n' + inv.note : '');
    el('Note', note);
    L.push(I + '  <ImportParams>\n' + I + '    <ReCalcTotals>' + esc(opt.recalc) + '</ReCalcTotals>\n' + I + '  </ImportParams>');
    if (opt.numbering === 'mrp' && opt.prefix) el('DocumentNumberPrefix', opt.prefix, 10);
    el('VariableSymbol', inv.varSym, 10);
    el('ConstantSymbol', inv.constSym, 8);
    el('PaymentDueDate', inv.dueDate);
    el('CurrRateAmount', '1.000000');
    el('CurrRate', '1.000000');
    el('SpecificSymbol', inv.specSym, 10);
    el('InvoiceType', 'F');
    var pay = lookup(parseMap(opt.payMap), inv.payName + ' ' + inv.payType);
    if (inv.payName && !pay) warn('Forma úhrady „' + inv.payName + '“ nie je namapovaná – v MRP ostane prázdna.');
    el('PaymentMeansCode', pay, 10);
    el('DeliveryTypeCode', lookup(parseMap(opt.shipMap), inv.shipName), 10);
    el('OrderNumber', inv.orderNo, 20);
    el('RecapitulativeStatementCode', p.recap, 1);
    el('Discount', '0.00');
    L.push(addressXml('Company', inv.buyer, warn, I + '  '));
    if (inv.delivery) L.push(addressXml('DeliveryAddress', inv.delivery, warn, I + '  '));

    L.push(I + '  <Items>');
    p.items.forEach(function (it) {
      var q = it.qty || 1;
      var d = (opt.codeInDescription && it.code ? it.code + ' ' : '') + it.name;
      d = clean(d, warn);
      if (d.length > 100) d = d.slice(0, 100);
      var X = I + '      ';
      L.push(I + '    <Item>');
      L.push(X + '<Description>' + esc(d) + '</Description>');
      L.push(X + '<RowType>1</RowType>');
      L.push(X + '<TaxCode>' + esc(p.taxCode) + '</TaxCode>');
      if (it.unit) L.push(X + '<UnitCode>' + esc(clean(it.unit).slice(0, 3)) + '</UnitCode>');
      L.push(X + '<Quantity>' + f(q, 6) + '</Quantity>');
      L.push(X + '<UnitPrice>' + f(it.base / q, 6) + '</UnitPrice>');
      L.push(X + '<TaxPercent>' + f(it.rate, 2) + '</TaxPercent>');
      L.push(X + '<TaxAmount>' + f(it.vat / q, 6) + '</TaxAmount>');
      L.push(X + '<DiscountPercent>0.00</DiscountPercent>');
      L.push(X + '<UnitDiscount>0.000000</UnitDiscount>');
      if (opt.costCentre) L.push(X + '<CostCentre>' + esc(opt.costCentre) + '</CostCentre>');
      L.push(X + '<RowSumType>1</RowSumType>');
      L.push(I + '    </Item>');
    });
    L.push(I + '  </Items>');

    L.push(I + '  <SumValues>');
    p.rates.forEach(function (x) {
      var type = x.rate === 0 ? 3 : (p.baseR.indexOf(x) >= 0 ? 1 : 2);
      var X = I + '      ';
      L.push(I + '    <SumValue>');
      L.push(X + '<TaxCode>' + esc(p.taxCode) + '</TaxCode>');
      L.push(X + '<TaxType>' + type + '</TaxType>');
      L.push(X + '<TaxPercent>' + f(x.rate, 2) + '</TaxPercent>');
      L.push(X + '<CurrencyCode>' + esc(inv.currency) + '</CurrencyCode>');
      L.push(X + '<Amount>' + f(x.base, 2) + '</Amount>');
      L.push(X + '<Tax>' + f(x.vat, 2) + '</Tax>');
      L.push(I + '    </SumValue>');
    });
    L.push(I + '  </SumValues>');
    return I + '<Invoice>\n' + L.join('\n') + '\n' + I + '</Invoice>';
  }

  function build(invoices, opt) {
    var prepared = invoices.map(function (inv) { return prepare(inv, opt); });
    var body = prepared.map(function (p) { return invoiceXml(p, opt); }).join('\n');
    var xml = '<?xml version="1.0" encoding="UTF-8"?>\n' +
      '<MRPKSData version="2.0" countryCode="' + esc(opt.homeCountry.toUpperCase()) + '" currencyCode="' + esc(opt.currency) + '">\n' +
      '  <!-- Source AppVendor="NETMALL s.r.o." AppName="Shoptet-MRP konverter" -->\n' +
      '  <IssuedInvoices>\n' + body + '\n  </IssuedInvoices>\n</MRPKSData>\n';
    return { xml: xml, prepared: prepared };
  }

  function detect(name, text) {
    var t = String(text || '').slice(0, 2000);
    if (/\.xlsx?$/i.test(name)) return 'xlsx';
    if (/dataPack|stormware/i.test(t)) return 'pohoda';
    if (/MRPKSData/.test(t)) return 'mrp';
    if (/invoiceCode/.test(t)) return 'csv';
    return 'unknown';
  }

  return { DEFAULTS: DEFAULTS, parseCSV: parseCSV, fromShoptetRows: fromShoptetRows, fromPohoda: fromPohoda, build: build, detect: detect, r2: r2 };
})();
if (typeof module !== 'undefined') module.exports = MRPCore;
