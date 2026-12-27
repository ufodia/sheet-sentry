import { afterEach, describe, expect, it } from 'vitest';
import { compareWorkbooks, titleOf } from '../src/core/compare.ts';
import { setLanguage } from '../src/core/language.ts';
import { findRefs, functions, literals, mapRefs, toR1C1 } from '../src/core/refs.ts';
import { markdownReport } from '../src/core/report.ts';
import { readWorkbook, writeWorkbook } from '../src/core/xlsx.ts';
import { demoWorkbooks } from '../src/demo.ts';

afterEach(() => setLanguage('en'));

describe('sheet names and names with letters outside ASCII', () => {
  it('reads the whole sheet name in an unquoted reference', () => {
    expect(findRefs('Özet!B2+Varsayımlar!$B$1').map((ref) => ref.sheet)).toEqual(['Özet', 'Varsayımlar']);
    expect(mapRefs('Özet!B2', (ref) => ({ ...ref, row: ref.row + 1 }))).toBe('Özet!B3');
    expect(toR1C1('Özet!B2', 0, 0)).toBe('ÖZET!R[1]C[1]');
  });

  it('does not find a cell address or a number inside a longer name', () => {
    expect(findRefs('KârB2+Çarpan_ı12')).toEqual([]);
    expect(literals('Büyüme2026*1.05')).toEqual([1.05]);
    expect(functions('ÖZEL.İŞLEV(A1)')).toEqual(['ÖZEL.İŞLEV']);
  });

  it('follows an inserted row on a sheet with a Turkish name', () => {
    const cells = { A1: 'Kira', B1: 10, A2: 'Maaş', B2: 20, A3: 'Toplam', B3: { f: 'SUM(B1:B2)', v: 30 } };
    const longer = {
      ...{ A1: 'Kira', B1: 10, A2: 'Yazılım', B2: 5, A3: 'Maaş', B3: 20 },
      ...{ A4: 'Toplam', B4: { f: 'SUM(B1:B3)', v: 35 } },
    };
    const before = readWorkbook(
      writeWorkbook([
        { name: 'Gider Özeti', cells: { A1: { f: 'Özet!B3', v: 30 } } },
        { name: 'Özet', cells },
      ]),
    );
    const after = readWorkbook(
      writeWorkbook([
        { name: 'Gider Özeti', cells: { A1: { f: 'Özet!B4', v: 35 } } },
        { name: 'Özet', cells: longer },
      ]),
    );
    const kinds = compareWorkbooks(before, after).changes.map((change) => change.kind);
    expect(kinds).not.toContain('references-changed');
  });
});

describe('the Turkish demo', () => {
  it('has the same findings in the same order as the English one', () => {
    const run = (language: 'en' | 'tr') => {
      const { original, edited } = demoWorkbooks(language);
      return compareWorkbooks(readWorkbook(original), readWorkbook(edited));
    };
    const english = run('en');
    const turkish = run('tr');
    const shape = (result: typeof english) =>
      result.changes.map((c) => [c.kind, c.severity, c.cell ?? null, c.originalCell ?? null]);
    expect(shape(turkish)).toEqual(shape(english));
    expect(turkish.counts).toEqual(english.counts);
    expect(turkish.sheets.map((s) => s.name)).toEqual(['Gelir', 'Giderler', 'Özet', 'Varsayımlar']);
  });

  it('writes findings and the report in Turkish, and keeps English as the default', () => {
    expect(titleOf('range-shrunk')).toBe('Range no longer covers all rows');
    setLanguage('tr');
    const { original, edited } = demoWorkbooks('tr');
    const result = compareWorkbooks(readWorkbook(original), readWorkbook(edited));
    const profit = result.changes.find((c) => c.cell === 'B3' && c.sheet === 'Özet');
    expect(profit?.detail).toBe('=B1-B2 yerine son sonucu olan 167.400 yazılmış. Artık güncellenmez.');
    const report = markdownReport(result, { original: 'a.xlsx', edited: 'b.xlsx' });
    expect(report).toContain('Aralık bütün satırları kapsamıyor');
    expect(report).not.toMatch(/\b(the|was|formula|changed|cells)\b/i);
  });
});
