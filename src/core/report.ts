import { titleOf, type CellState, type Comparison } from './compare.ts';
import { t } from './language.ts';

export const TOOL = { name: 'Sheet Sentry', version: '1.0.0', url: 'https://github.com/ufodia/sheet-sentry' };

const show = (s?: CellState) =>
  !s ? '' : s.formula !== undefined ? `=${s.formula}` : s.value === undefined ? '' : String(s.value);

export function jsonReport(
  result: Comparison,
  files: { original: string; edited: string },
  now = new Date(),
): string {
  return (
    JSON.stringify(
      {
        tool: TOOL,
        generatedAt: now.toISOString(),
        files,
        verdict: result.verdict,
        counts: result.counts,
        compared: result.compared,
        sheets: result.sheets.map((s) => ({
          name: s.name,
          status: s.status,
          rowsInserted: s.inserted,
          rowsDeleted: s.deleted,
        })),
        changes: result.changes.map((c) => ({
          severity: c.severity,
          kind: c.kind,
          title: titleOf(c.kind),
          sheet: c.sheet,
          cell: c.cell ?? null,
          originalCell: c.originalCell ?? null,
          before: c.before ?? null,
          after: c.after ?? null,
          expectedFormula: c.expected ? `=${c.expected}` : null,
          detail: c.detail,
          notes: c.notes,
        })),
      },
      null,
      2,
    ) + '\n'
  );
}

/** Neutralize formula-like fields, including leading whitespace/control characters. */
const csvCell = (v: string) => {
  const safe = /^[\s\u0000-\u001f]*[=+\-@]/.test(v) || /^[\t\r\n]/.test(v) ? `'${v}` : v;
  return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
};

export function csvReport(result: Comparison): string {
  const rows = [['severity', 'kind', 'sheet', 'cell', 'original_cell', 'before', 'after', 'detail']];
  for (const c of result.changes)
    rows.push([
      c.severity,
      c.kind,
      c.sheet,
      c.cell ?? '',
      c.originalCell ?? '',
      show(c.before),
      show(c.after),
      c.detail,
    ]);
  return rows.map((r) => r.map(csvCell).join(',')).join('\n') + '\n';
}

const verdictText = (verdict: Comparison['verdict']) =>
  ({
    risky: t(
      'Risky — critical changes need review before this workbook is used',
      'Riskli: kritik değişiklikler incelenmeden bu çalışma kitabını kullanmayın',
    ),
    review: t(
      'Review — formulas or structure changed in ways that need a second look',
      'İncelenmeli: formüller ya da yapı ikinci bir bakış isteyecek biçimde değişmiş',
    ),
    minor: t(
      'Minor — values or presentation changed; no formula risks found',
      'Küçük değişiklik: değerler ya da görünüm değişmiş, formül riski bulunmadı',
    ),
    clean: t(
      'Clean — no review findings within the supported comparison scope',
      'Temiz: desteklenen karşılaştırma kapsamında bulgu yok',
    ),
  })[verdict];

const severityText = (severity: Comparison['changes'][number]['severity']) =>
  t(severity, { critical: 'kritik', high: 'yüksek', medium: 'orta', low: 'düşük', info: 'bilgi' }[severity]);

export function markdownReport(
  result: Comparison,
  files: { original: string; edited: string },
  now = new Date(),
): string {
  const esc = (s: string) =>
    s
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/\\/g, '\\\\')
      .replace(/([|*\[\]`_])/g, '\\$1')
      .replace(/[\r\n]+/g, ' ');
  const lines = [
    t('# Sheet Sentry review', '# Sheet Sentry incelemesi'),
    '',
    `**${esc(files.original)}** → **${esc(files.edited)}** · ${now.toISOString().slice(0, 10)}`,
    '',
    `**${t('Verdict', 'Sonuç')}:** ${verdictText(result.verdict)}`,
    '',
    t('| Critical | High | Medium | Low | Info |', '| Kritik | Yüksek | Orta | Düşük | Bilgi |'),
    `| ---: | ---: | ---: | ---: | ---: |`,
    `| ${result.counts.critical} | ${result.counts.high} | ${result.counts.medium} | ${result.counts.low} | ${result.counts.info} |`,
    '',
    t(
      `${result.compared.cells} cells and ${result.compared.formulas} formulas compared.`,
      `${result.compared.cells} hücre ve ${result.compared.formulas} formül karşılaştırıldı.`,
    ),
    t(
      'Review aid only: formulas are not recalculated and unsupported workbook features are not audited.',
      'Yalnızca inceleme yardımcısıdır: formüller yeniden hesaplanmaz, desteklenmeyen özellikler denetlenmez.',
    ),
    '',
    t('## Changes to review', '## İncelenecek değişiklikler'),
    '',
    t('| Severity | Where | What | Detail |', '| Önem | Yer | Değişiklik | Ayrıntı |'),
    '| --- | --- | --- | --- |',
  ];
  for (const c of result.changes.filter((x) => x.severity !== 'info'))
    lines.push(
      `| ${severityText(c.severity)} | ${esc(c.sheet)}${c.cell ? '!' + c.cell : ''} | ${titleOf(c.kind)} | ${esc(c.notes.join('; ') || c.detail)} |`,
    );
  const info = result.changes.filter((x) => x.severity === 'info').length;
  if (info)
    lines.push(
      '',
      t(
        `${info} recalculated result(s) and inserted-row notes are listed in the JSON and CSV exports.`,
        `Yeniden hesaplanan sonuçlar ve eklenen satır notları (${info}) JSON ve CSV dosyalarında listelenir.`,
      ),
    );
  lines.push('');
  return lines.join('\n');
}
