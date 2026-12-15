// License Builder — shared domain core: dates, money in words, ids.
// A plain browser script, also loaded by the Node tests. Attaches to globalThis.LB.
(function (root) {
  'use strict';
  const LB = root.LB = root.LB || {};

  class LbError extends Error {
    constructor(code, message) { super(message); this.name = 'LbError'; this.code = code; }
  }

  const MONTHS = Object.freeze(['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']);
  const CURRENCIES = Object.freeze({
    BYN: { code: 'BYN', label: 'BYN — белорусский рубль', one: 'белорусский рубль', few: 'белорусских рубля', many: 'белорусских рублей' },
    RUB: { code: 'RUB', label: 'RUB — российский рубль', one: 'российский рубль', few: 'российских рубля', many: 'российских рублей' },
  });
  const TRANSLIT = { 'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'e', 'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'i', 'к': 'k', 'л': 'l', 'м': 'm', 'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't', 'у': 'u', 'ф': 'f', 'х': 'h', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'sh', 'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e', 'ю': 'yu', 'я': 'ya' };

  function plural(number, one, few, many) {
    const rest = ((number % 100) + 100) % 100;
    if (rest >= 11 && rest <= 14) return many;
    if (rest % 10 === 1) return one;
    return rest % 10 >= 2 && rest % 10 <= 4 ? few : many;
  }

  // Same rules as the retained VBA STF_ParseMoney: digits only, no separators, up to two decimals.
  function parseMoney(raw) {
    const value = String(raw == null ? '' : raw).replace(/,/g, '.').replace(/[\s\u00a0\u202f]+$/, '').replace(/^[\s\u00a0\u202f]+/, '');
    const at = value.indexOf('.');
    let whole = value, fraction = '';
    if (at > 0) {
      whole = value.slice(0, at); fraction = value.slice(at + 1);
      if (fraction.length < 1 || fraction.length > 2) throw new LbError('money', 'В сумме допускается один или два знака после запятой.');
    }
    if (whole.length === 0 || whole.length > 12) throw new LbError('money', 'Сумма должна быть от 0 до 999999999999,99.');
    if (whole.length > 1 && whole.charAt(0) === '0') throw new LbError('money', 'Уберите ведущие нули в сумме.');
    if (!/^\d+$/.test(whole + fraction)) throw new LbError('money', 'Введите сумму цифрами без пробелов, знаков валюты и разделителей тысяч.');
    return { whole, cents: (fraction + '00').slice(0, 2) };
  }

  const ONES = ['', 'один', 'два', 'три', 'четыре', 'пять', 'шесть', 'семь', 'восемь', 'девять'];
  const TEENS = ['десять', 'одиннадцать', 'двенадцать', 'тринадцать', 'четырнадцать', 'пятнадцать', 'шестнадцать', 'семнадцать', 'восемнадцать', 'девятнадцать'];
  const TENS = ['', '', 'двадцать', 'тридцать', 'сорок', 'пятьдесят', 'шестьдесят', 'семьдесят', 'восемьдесят', 'девяносто'];
  const HUNDREDS = ['', 'сто', 'двести', 'триста', 'четыреста', 'пятьсот', 'шестьсот', 'семьсот', 'восемьсот', 'девятьсот'];

  function group(value, female) {
    const parts = [HUNDREDS[Math.floor(value / 100)]];
    const rest = value % 100;
    if (rest >= 10 && rest <= 19) parts.push(TEENS[rest - 10]);
    else {
      parts.push(TENS[Math.floor(rest / 10)]);
      const unit = rest % 10;
      parts.push(female && unit === 1 ? 'одна' : female && unit === 2 ? 'две' : ONES[unit]);
    }
    return parts.filter(Boolean).join(' ');
  }

  // Same result as the retained VBA STF_MoneyWords.
  function moneyWords(raw, currencyCode) {
    const code = String(currencyCode || '').trim().toUpperCase();
    const currency = CURRENCIES[code];
    if (!currency) throw new LbError('currency', 'Поддерживаются валюты BYN и RUB.');
    const { whole, cents } = parseMoney(raw);
    const padded = whole.padStart(12, '0');
    const parts = [];
    for (let i = 0; i < 4; i++) {
      const value = Number(padded.slice(i * 3, i * 3 + 3));
      if (!value) continue;
      parts.push(group(value, i === 2));
      if (i === 0) parts.push(plural(value, 'миллиард', 'миллиарда', 'миллиардов'));
      if (i === 1) parts.push(plural(value, 'миллион', 'миллиона', 'миллионов'));
      if (i === 2) parts.push(plural(value, 'тысяча', 'тысячи', 'тысяч'));
    }
    const rubles = parts.length ? parts.join(' ') : 'ноль';
    const last = Number(padded.slice(-3));
    const kopecks = Number(cents);
    return `${rubles} ${plural(last, currency.one, currency.few, currency.many)} ${cents} ${plural(kopecks, 'копейка', 'копейки', 'копеек')}`;
  }

  function pad(number, size) { return String(number).padStart(size, '0'); }

  function validDate(year, month, day) {
    if (year < 100 || month < 1 || month > 12 || day < 1 || day > 31) return false;
    const date = new Date(Date.UTC(year, month - 1, day));
    return date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day;
  }

  // Accepts «2 декабря 2016 года», 02.12.2016 and 2016-12-02, like the retained VBA STF_NormalizeDate.
  function normalizeDate(raw, label) {
    const name = label || 'Дата';
    const bad = () => new LbError('date', `${name}: введите действительную дату, например 2 декабря 2016 года, 02.12.2016 или 2016-12-02.`);
    const value = String(raw == null ? '' : raw).toLowerCase().replace(/[\u00a0\u202f]/g, ' ').trim().replace(/\s+/g, ' ');
    let day, month, year;
    if (value.length === 10 && value.charAt(2) === '.' && value.charAt(5) === '.') {
      day = value.slice(0, 2); month = value.slice(3, 5); year = value.slice(6);
    } else if (value.length === 10 && value.charAt(4) === '-' && value.charAt(7) === '-') {
      year = value.slice(0, 4); month = value.slice(5, 7); day = value.slice(8);
    } else {
      const parts = value.split(' ');
      if (parts.length !== 4 || parts[3] !== 'года') throw bad();
      day = parts[0]; month = String(MONTHS.indexOf(parts[1]) + 1); year = parts[2];
    }
    if (!/^\d{1,2}$/.test(day) || !/^\d{1,2}$/.test(month) || !/^\d{4}$/.test(year)) throw bad();
    const d = Number(day), m = Number(month), y = Number(year);
    if (!validDate(y, m, d)) throw bad();
    return { year: y, month: m, day: d, iso: `${pad(y, 4)}-${pad(m, 2)}-${pad(d, 2)}`, ru: `${d} ${MONTHS[m - 1]} ${pad(y, 4)} года` };
  }

  // The written form follows the shape of the template's example: day in quotes, dotted, or long Russian.
  function formatDate(date, example) {
    const sample = example || '';
    if (sample.indexOf('«') !== -1) return `«${date.day}» ${MONTHS[date.month - 1]} ${pad(date.year, 4)} года`;
    if (sample.indexOf('.') !== -1) return `${pad(date.day, 2)}.${pad(date.month, 2)}.${pad(date.year, 4)}`;
    return `${date.day} ${MONTHS[date.month - 1]} ${pad(date.year, 4)} года`;
  }

  function todayISO() {
    const now = new Date();
    return `${pad(now.getFullYear(), 4)}-${pad(now.getMonth() + 1, 2)}-${pad(now.getDate(), 2)}`;
  }

  function nowISO() { return new Date().toISOString(); }

  // Latin text, digits and single dashes: safe as a file name and as a field or type id.
  function slug(value) {
    let out = '';
    for (const ch of String(value || '').toLowerCase()) out += /^[a-z0-9]$/.test(ch) ? ch : TRANSLIT[ch] !== undefined ? TRANSLIT[ch] : '-';
    return out.replace(/-{2,}/g, '-').replace(/^-|-$/g, '') || 'type';
  }

  function newId(bytes) {
    const buffer = new Uint8Array(bytes || 6);
    root.crypto.getRandomValues(buffer);
    return Array.from(buffer, b => b.toString(16).padStart(2, '0')).join('');
  }

  function cleanText(value) { return String(value == null ? '' : value).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, ''); }

  Object.assign(LB, { LbError, MONTHS, CURRENCIES, plural, parseMoney, moneyWords, normalizeDate, formatDate, todayISO, nowISO, slug, newId, cleanText });
})(typeof globalThis !== 'undefined' ? globalThis : this);
