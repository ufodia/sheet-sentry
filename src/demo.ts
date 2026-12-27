import type { Language } from './core/language.ts';
import { writeWorkbook, type SheetSpec } from './core/xlsx.ts';

/**
 * A synthetic Q3 budget and the version an AI assistant returned after being
 * asked to "add a Marketing line to costs and tidy up the summary".
 *
 * The edit also, silently: left the cost total's SUM range short, hardcoded
 * the profit, wrapped the margin in IFERROR, changed a growth factor,
 * shortened a monthly total, mistyped an input, hid a row, hid the
 * assumptions sheet and pointed the TaxRate name at a different cell.
 * Cached values are what Excel would calculate for each version. Only the names
 * and labels change with the language; cells, formulas and edits stay the same.
 */

const ENGLISH = {
  assumptions: 'Assumptions',
  taxRate: 'Tax rate',
  reserve: 'Reserve',
  revenue: 'Revenue',
  product: 'Product',
  jul: 'Jul',
  aug: 'Aug',
  sep: 'Sep',
  q3: 'Q3',
  starter: 'Starter',
  pro: 'Pro',
  enterprise: 'Enterprise',
  total: 'Total',
  nextQuarter: 'Next quarter (growth)',
  costs: 'Costs',
  item: 'Item',
  salaries: 'Salaries',
  hosting: 'Hosting',
  marketing: 'Marketing',
  software: 'Software',
  office: 'Office',
  totalCosts: 'Total costs',
  summary: 'Summary',
  profit: 'Profit',
  tax: 'Tax',
  netProfit: 'Net profit',
  netMargin: 'Net margin',
  costRatio: 'Cost ratio',
  taxName: 'TaxRate',
};
type Words = typeof ENGLISH;

const WORDS: Record<Language, Words> = {
  en: ENGLISH,
  tr: {
    assumptions: 'Varsayımlar',
    taxRate: 'Vergi oranı',
    reserve: 'Yedek akçe',
    revenue: 'Gelir',
    product: 'Ürün',
    jul: 'Tem',
    aug: 'Ağu',
    sep: 'Eyl',
    q3: '3. çeyrek',
    starter: 'Başlangıç',
    pro: 'Pro',
    enterprise: 'Kurumsal',
    total: 'Toplam',
    nextQuarter: 'Sonraki çeyrek (büyüme)',
    costs: 'Giderler',
    item: 'Kalem',
    salaries: 'Maaşlar',
    hosting: 'Barındırma',
    marketing: 'Pazarlama',
    software: 'Yazılım',
    office: 'Ofis',
    totalCosts: 'Toplam gider',
    summary: 'Özet',
    profit: 'Kâr',
    tax: 'Vergi',
    netProfit: 'Net kâr',
    netMargin: 'Net kâr marjı',
    costRatio: 'Gider oranı',
    taxName: 'VergiOrani',
  },
};

const assumptions = (w: Words, state?: 'hidden'): SheetSpec => ({
  name: w.assumptions,
  state,
  cells: { A1: w.taxRate, B1: { v: 0.2, fmt: 'percent' }, A2: w.reserve, B2: { v: 0.1, fmt: 'percent' } },
});

function revenue(w: Words, aug: number, d5: string, growth: number): SheetSpec {
  const rows = {
    [w.starter]: [12000, 12600, 13230],
    [w.pro]: [28000, 29400, 30870],
    [w.enterprise]: [54000, aug, 61000],
  };
  const cells: SheetSpec['cells'] = { A1: w.product, B1: w.jul, C1: w.aug, D1: w.sep, E1: w.q3 };
  const totals = [0, 0, 0];
  let q3 = 0;
  Object.entries(rows).forEach(([name, months], i) => {
    const r = i + 2;
    cells[`A${r}`] = name;
    months.forEach((v, m) => {
      cells[`${'BCD'[m]}${r}`] = v;
      totals[m] += v;
    });
    const sum = months.reduce((a, b) => a + b, 0);
    q3 += sum;
    cells[`E${r}`] = { f: `SUM(B${r}:D${r})`, v: sum };
  });
  const d5Value = d5 === 'SUM(D2:D4)' ? totals[2] : 13230 + 30870;
  cells.A5 = w.total;
  cells.B5 = { f: 'SUM(B2:B4)', v: totals[0] };
  cells.C5 = { f: 'SUM(C2:C4)', v: totals[1] };
  cells.D5 = { f: d5, v: d5Value };
  cells.E5 = { f: 'SUM(E2:E4)', v: q3 };
  cells.A7 = w.nextQuarter;
  cells.B7 = { f: `E5*${growth}`, v: Math.round(q3 * growth * 100) / 100 };
  return { name: w.revenue, cells };
}

export function demoWorkbooks(language: Language = 'en'): { original: Uint8Array; edited: Uint8Array } {
  const w = WORDS[language];
  // ——— Original ———
  const rev = 37830 + 88270 + 169000;
  const cost = 98000 + 14500 + 6200 + 9000;
  const profit = rev - cost;
  const tax = profit * 0.2;
  const original = writeWorkbook(
    [
      revenue(w, 54000, 'SUM(D2:D4)', 1.05),
      {
        name: w.costs,
        cells: {
          A1: w.item,
          B1: w.q3,
          A2: w.salaries,
          B2: 98000,
          A3: w.hosting,
          B3: 14500,
          A4: w.software,
          B4: 6200,
          A5: w.office,
          B5: 9000,
          A6: w.totalCosts,
          B6: { f: 'SUM(B2:B5)', v: cost },
        },
      },
      {
        name: w.summary,
        cells: {
          A1: w.revenue,
          B1: { f: `${w.revenue}!E5`, v: rev },
          A2: w.costs,
          B2: { f: `${w.costs}!B6`, v: cost },
          A3: w.profit,
          B3: { f: 'B1-B2', v: profit },
          A4: w.tax,
          B4: { f: `B3*${w.taxName}`, v: tax },
          A5: w.netProfit,
          B5: { f: 'B3-B4', v: profit - tax },
          A6: w.netMargin,
          B6: { f: 'B5/B1', v: (profit - tax) / rev, fmt: 'percent' },
          A7: w.costRatio,
          B7: { f: 'B2/B1', v: cost / rev, fmt: 'percent' },
        },
      },
      assumptions(w),
    ],
    { [w.taxName]: `${w.assumptions}!$B$1` },
  );

  // ——— AI edit ———
  const rev2 = 37830 + 88270 + (54000 + 45000 + 61000);
  const cost2 = 98000 + 14500 + 12000 + 6200; // the SUM misses Office
  const hardcodedProfit = profit; // pasted value from the old file
  const tax2 = hardcodedProfit * 0.1; // TaxRate now points at the 10 % reserve
  const edited = writeWorkbook(
    [
      revenue(w, 45000, 'SUM(D2:D3)', 1.08),
      {
        name: w.costs,
        hiddenRows: [4],
        cells: {
          A1: w.item,
          B1: w.q3,
          A2: w.salaries,
          B2: 98000,
          A3: w.hosting,
          B3: 14500,
          A4: w.marketing,
          B4: 12000,
          A5: w.software,
          B5: 6200,
          A6: w.office,
          B6: 9000,
          A7: w.totalCosts,
          B7: { f: 'SUM(B2:B5)', v: cost2 },
        },
      },
      {
        name: w.summary,
        cells: {
          A1: w.revenue,
          B1: { f: `${w.revenue}!E5`, v: rev2 },
          A2: w.costs,
          B2: { f: `${w.costs}!B7`, v: cost2 },
          A3: w.profit,
          B3: hardcodedProfit,
          A4: w.tax,
          B4: { f: `B3*${w.taxName}`, v: tax2 },
          A5: w.netProfit,
          B5: { f: 'B3-B4', v: hardcodedProfit - tax2 },
          A6: w.netMargin,
          B6: { f: 'IFERROR(B5/B1,0)', v: (hardcodedProfit - tax2) / rev2, fmt: 'percent' },
          A7: w.costRatio,
          B7: { f: 'B2/B1', v: cost2 / rev2, fmt: 'percent' },
        },
      },
      assumptions(w, 'hidden'),
    ],
    { [w.taxName]: `${w.assumptions}!$B$2` },
  );
  return { original, edited };
}
