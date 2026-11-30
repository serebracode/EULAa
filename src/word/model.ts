import type { LicenseBlock } from "../data.test-blocks";
export type Currency = "BYN" | "RUB";
export type Module = LicenseBlock & {
  requires?: string[];
  excludes?: string[];
};
export type Party = { name: string; requisites: string };
export type Project = {
  id: string;
  number: string;
  date: string;
  currency: Currency;
  amount: string;
  licensor: Party;
  licensee: Party;
  variables: Record<string, string>;
  frame: Module[];
  modules: Module[];
  selected: string[];
  invoice: Module;
  act: Module;
};
const one = [
  "",
  "один",
  "два",
  "три",
  "четыре",
  "пять",
  "шесть",
  "семь",
  "восемь",
  "девять",
];
const teen = [
  "десять",
  "одиннадцать",
  "двенадцать",
  "тринадцать",
  "четырнадцать",
  "пятнадцать",
  "шестнадцать",
  "семнадцать",
  "восемнадцать",
  "девятнадцать",
];
const tens = [
  "",
  "",
  "двадцать",
  "тридцать",
  "сорок",
  "пятьдесят",
  "шестьдесят",
  "семьдесят",
  "восемьдесят",
  "девяносто",
];
const hundreds = [
  "",
  "сто",
  "двести",
  "триста",
  "четыреста",
  "пятьсот",
  "шестьсот",
  "семьсот",
  "восемьсот",
  "девятьсот",
];
function plural(n: number, forms: string[]) {
  return forms[
    n % 100 >= 11 && n % 100 <= 14
      ? 2
      : n % 10 === 1
        ? 0
        : n % 10 >= 2 && n % 10 <= 4
          ? 1
          : 2
  ];
}
function group(n: number, female = false) {
  return [
    hundreds[Math.floor(n / 100)],
    n % 100 < 20 && n % 100 >= 10
      ? teen[n % 10]
      : [
          tens[Math.floor((n % 100) / 10)],
          female && n % 10 === 1
            ? "одна"
            : female && n % 10 === 2
              ? "две"
              : one[n % 10],
        ]
          .filter(Boolean)
          .join(" "),
  ]
    .filter(Boolean)
    .join(" ");
}
export function parseAmount(value: string): number {
  if (!/^(0|[1-9]\d{0,11})([.,]\d{1,2})?$/.test(value))
    throw new Error(
      "Сумма: от 0 до 999999999999,99, максимум два знака после запятой",
    );
  const [whole, fraction = ""] = value.replace(",", ".").split(".");
  return Number(whole) * 100 + Number(fraction.padEnd(2, "0"));
}
export function moneyWords(value: string, currency: Currency): string {
  const cents = parseAmount(value),
    n = Math.floor(cents / 100);
  const scales = [
    ["", "", ""],
    ["тысяча", "тысячи", "тысяч"],
    ["миллион", "миллиона", "миллионов"],
    ["миллиард", "миллиарда", "миллиардов"],
  ];
  const words: string[] = [];
  for (let i = 3; i >= 0; i--) {
    const part = Math.floor(n / 1000 ** i) % 1000;
    if (part)
      words.push(group(part, i === 1), i ? plural(part, scales[i]) : "");
  }
  return `${words.filter(Boolean).join(" ") || "ноль"} ${currency === "BYN" ? plural(n, ["белорусский рубль", "белорусских рубля", "белорусских рублей"]) : plural(n, ["российский рубль", "российских рубля", "российских рублей"])} ${String(cents % 100).padStart(2, "0")} ${plural(cents % 100, ["копейка", "копейки", "копеек"])}`;
}
export function variables(p: Project): Record<string, string> {
  return Object.assign(Object.create(null), {
    ...p.variables,
    number: p.number,
    date: p.date,
    currency: p.currency,
    amount: p.amount,
    amountWords: moneyWords(p.amount, p.currency),
    licensor: p.licensor.name,
    licensee: p.licensee.name,
    licensorRequisites: p.licensor.requisites,
    licenseeRequisites: p.licensee.requisites,
  });
}
export function paragraphs(b: Module): string[] {
  // Word builder uses plain text; existing rich HTML must be explicitly converted by the user.
  if (b.paragraphs?.length) return b.paragraphs;
  if (/<[a-z][\s\S]*>/i.test(b.body))
    throw new Error(
      `Модуль «${b.title}»: перенесите форматированный текст в Word или в поле paragraphs`,
    );
  return b.body.split(/\n+/).filter((s) => s.trim());
}
export function assertProject(value: unknown): asserts value is Project {
  const p = value as Project;
  const block = (b: Module) =>
    b &&
    typeof b.id === "string" &&
    typeof b.title === "string" &&
    typeof b.body === "string" &&
    (!b.paragraphs ||
      (Array.isArray(b.paragraphs) &&
        b.paragraphs.every((x) => typeof x === "string"))) &&
    (!b.requires ||
      (Array.isArray(b.requires) &&
        b.requires.every((x) => typeof x === "string"))) &&
    (!b.excludes ||
      (Array.isArray(b.excludes) &&
        b.excludes.every((x) => typeof x === "string")));
  if (
    !p ||
    typeof p !== "object" ||
    !["id", "number", "date", "currency", "amount"].every(
      (k) => typeof (p as unknown as Record<string, unknown>)[k] === "string",
    ) ||
    !p.licensor ||
    !p.licensee ||
    ![
      p.licensor.name,
      p.licensee.name,
      p.licensor.requisites,
      p.licensee.requisites,
    ].every((x) => typeof x === "string") ||
    !p.variables ||
    typeof p.variables !== "object" ||
    Array.isArray(p.variables) ||
    !Object.values(p.variables).every((x) => typeof x === "string") ||
    !Array.isArray(p.frame) ||
    !p.frame.every(block) ||
    !Array.isArray(p.modules) ||
    !p.modules.every(block) ||
    !Array.isArray(p.selected) ||
    !p.selected.every((x) => typeof x === "string") ||
    !block(p.invoice) ||
    !block(p.act)
  )
    throw new Error("Некорректная структура шаблона");
}
export function validate(p: Project): string[] {
  const errors: string[] = [];
  try {
    assertProject(p);
  } catch (e) {
    return [(e as Error).message];
  }
  try {
    parseAmount(p.amount);
  } catch (e) {
    errors.push((e as Error).message);
  }
  if (!["BYN", "RUB"].includes(p.currency))
    errors.push("Поддерживаются BYN и RUB");
  if (
    !p.number.trim() ||
    !/^\d{4}-\d{2}-\d{2}$/.test(p.date) ||
    Number.isNaN(Date.parse(p.date)) ||
    (!Number.isNaN(Date.parse(p.date)) &&
      new Date(p.date).toISOString().slice(0, 10) !== p.date)
  )
    errors.push("Укажите номер и дату договора");
  if (
    ![
      p.licensor.name,
      p.licensee.name,
      p.licensor.requisites,
      p.licensee.requisites,
    ].every((x) => x.trim())
  )
    errors.push("Заполните стороны и реквизиты");
  if (p.frame.some((b) => b.blockType === "modules") && !p.selected.length)
    errors.push("Выберите модули для статьи сборки");
  if (!p.frame.length) errors.push("Шаблон договора пуст");
  const all = [...p.frame, ...p.modules, p.invoice, p.act];
  if (new Set(all.map((b) => b.id)).size !== all.length)
    errors.push("Идентификаторы модулей должны быть уникальными");
  if (new Set(p.selected).size !== p.selected.length)
    errors.push("Повтор выбранного модуля");
  for (const id of p.selected) {
    const b = p.modules.find((b) => b.id === id);
    if (!b) {
      errors.push(`Не найден модуль ${id}`);
      continue;
    }
    for (const dep of b.requires ?? [])
      if (!p.selected.includes(dep))
        errors.push(`${b.title}: требуется ${dep}`);
    for (const conflict of b.excludes ?? [])
      if (p.selected.includes(conflict))
        errors.push(`${b.title}: противоречие с ${conflict}`);
  }
  let vars: Record<string, string> = Object.create(null);
  try {
    vars = variables(p);
  } catch {
    /* amount error already reported */
  }
  const used = [
    ...p.frame.filter((b) => b.blockType !== "modules"),
    ...p.selected
      .map((id) => p.modules.find((b) => b.id === id))
      .filter((b): b is Module => !!b),
    p.invoice,
    p.act,
  ];
  for (const b of used) {
    try {
      const text = paragraphs(b).join("\n");
      if (!text.trim()) errors.push(`Пустой текст: ${b.title}`);
      for (const match of text.matchAll(/\{\{([^{}]+)\}\}/g))
        if (!vars[match[1]]?.trim())
          errors.push(`${b.title}: не заполнено {{${match[1]}}}`);
    } catch (e) {
      errors.push((e as Error).message);
    }
  }
  return [...new Set(errors)];
}
export type Line = {
  text: string;
  heading?: boolean;
  numbering?: { level: number; reference: string };
};
export function renderSections(p: Project): Line[][] {
  const errors = validate(p);
  if (errors.length) throw new Error(errors.join("\n"));
  const vars = variables(p);
  const fill = (s: string) =>
    s.replace(/\{\{([^{}]+)\}\}/g, (_, key: string) => vars[key]);

  const contract: {
    text: string;
    heading?: boolean;
    numbering?: { level: number; reference: string };
  }[] = [];
  for (const b of p.frame) {
    if (b.blockType === "title" || b.blockType === "preamble") {
      contract.push(
        ...paragraphs(b).map((text) => ({
          text: fill(text),
          heading: b.blockType === "title",
        })),
      );
      continue;
    }
    contract.push({
      text: fill(b.title),
      heading: true,
      numbering: { level: 0, reference: "articles" },
    });
    const blocks =
      b.blockType === "modules"
        ? p.selected.map((id) => p.modules.find((m) => m.id === id)!)
        : [b];
    for (const m of blocks)
      for (const text of paragraphs(m))
        contract.push({
          text: fill(text),
          numbering: { level: 1, reference: "articles" },
        });
  }
  return [
    contract,
    paragraphs(p.invoice).map((text) => ({ text: fill(text) })),
    paragraphs(p.act).map((text) => ({ text: fill(text) })),
  ];
}
