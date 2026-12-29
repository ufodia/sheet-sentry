/**
 * Sheet Sentry command line: compare two workbooks and print a Markdown review.
 *
 *   npm run review -- original.xlsx edited.xlsx [--json report.json] [--csv changes.csv] [--fail-on high]
 *
 * Exit codes: 0 = no change at or above --fail-on, 1 = changes at or above
 * --fail-on or a failed assertion, 2 = usage or file error, 3 = required cached value unavailable.
 */
import { readFile, realpath, stat, writeFile } from 'node:fs/promises';
import path from 'node:path';
import { compareWorkbooks, type Severity } from './core/compare.ts';
import { csvReport, jsonReport, markdownReport } from './core/report.ts';
import { readWorkbook } from './core/xlsx.ts';
import { parseAddress } from './core/refs.ts';

const LEVELS: Severity[] = ['critical', 'high', 'medium', 'low', 'info'];

async function main(argv: string[]): Promise<number> {
  const usage =
    'Usage: npm run review -- <original.xlsx> <edited.xlsx> [--json file] [--csv file] [--fail-on critical|high|medium|low|info] [--require-formula Sheet!A1]... [--require-cached-value Sheet!A1]...';
  if (argv.length === 1 && argv[0] === '--help') {
    console.log(usage);
    return 0;
  }
  const positional: string[] = [];
  const flags = new Map<string, string>();
  const requiredFormulas: { sheet: string; cell: string }[] = [];
  const requiredValues: { sheet: string; cell: string }[] = [];
  let options = true;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (options && arg === '--') options = false;
    else if (options && arg.startsWith('--')) {
      const name = arg.slice(2);
      if (name === 'require-formula' || name === 'require-cached-value') {
        const value = argv[++i] ?? '';
        const separator = value.lastIndexOf('!');
        const sheet = value.slice(0, separator);
        const cell = value.slice(separator + 1).toUpperCase();
        if (separator < 1 || sheet.startsWith('--') || !/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(cell)) {
          console.error(`Invalid or missing --${name} address: ${value}\n${usage}`);
          return 2;
        }
        try {
          parseAddress(cell);
        } catch {
          console.error(`--${name} address is outside Excel's limits: ${value}`);
          return 2;
        }
        (name === 'require-formula' ? requiredFormulas : requiredValues).push({ sheet, cell });
        continue;
      }
      if (
        !['json', 'csv', 'fail-on'].includes(name) ||
        flags.has(name) ||
        !argv[i + 1] ||
        argv[i + 1].startsWith('--')
      ) {
        console.error(`Invalid or missing option: ${arg}\n${usage}`);
        return 2;
      }
      flags.set(name, argv[++i]);
    } else positional.push(arg);
  }
  if (positional.length !== 2) {
    console.error(usage);
    return 2;
  }
  const failOn = (flags.get('fail-on') ?? 'critical') as Severity;
  if (!LEVELS.includes(failOn)) {
    console.error(`--fail-on must be one of ${LEVELS.join(', ')}`);
    return 2;
  }
  const [a, b] = positional;
  let result;
  const formulaFailures: string[] = [];
  const unavailableValues: string[] = [];
  try {
    // Reject aliases too: an output symlink or hard link must never overwrite either input.
    const inputs = await Promise.all([a, b].map(fileIdentity));
    const outputs = await Promise.all(
      [...flags].filter(([key]) => key === 'json' || key === 'csv').map(([, file]) => fileIdentity(file)),
    );
    for (let i = 0; i < outputs.length; i++) {
      if ([...inputs, ...outputs.slice(0, i)].some((file) => sameFile(file, outputs[i])))
        throw new Error('Report outputs must be separate files and must not overwrite an input workbook.');
    }
    const original = readWorkbook(new Uint8Array(await readFile(a)));
    const edited = readWorkbook(new Uint8Array(await readFile(b)));
    for (const { sheet, cell } of requiredFormulas) {
      const target = edited.sheets.find((s) => s.name === sheet)?.cells.get(cell);
      if (!target?.formula) formulaFailures.push(`${sheet}!${cell}`);
    }
    for (const { sheet, cell } of requiredValues) {
      const target = edited.sheets.find((s) => s.name === sheet)?.cells.get(cell);
      if (!target?.formula) formulaFailures.push(`${sheet}!${cell}`);
      else if (target.value === undefined) unavailableValues.push(`${sheet}!${cell}`);
    }
    result = compareWorkbooks(original, edited);
  } catch (error) {
    console.error(`Could not review the workbooks: ${(error as Error).message}`);
    return 2;
  }
  const files = { original: path.basename(a), edited: path.basename(b) };
  try {
    if (flags.get('json')) await writeFile(flags.get('json')!, jsonReport(result, files));
    if (flags.get('csv')) await writeFile(flags.get('csv')!, csvReport(result));
  } catch (error) {
    console.error(`Could not write a report: ${(error as Error).message}`);
    return 2;
  }
  process.stdout.write(markdownReport(result, files));
  for (const cell of formulaFailures) console.error(`Required formula missing in edited workbook: ${cell}`);
  for (const cell of unavailableValues) console.error(`Required cached formula value unavailable: ${cell}`);
  const threshold = LEVELS.indexOf(failOn);
  const failing = LEVELS.slice(0, threshold + 1).reduce((n, s) => n + result.counts[s], 0);
  return failing > 0 || formulaFailures.length > 0 ? 1 : unavailableValues.length > 0 ? 3 : 0;
}

async function fileIdentity(file: string) {
  const resolved = await realpath(file).catch(async (error: NodeJS.ErrnoException) => {
    if (error.code !== 'ENOENT') throw error;
    return path.join(await realpath(path.dirname(path.resolve(file))), path.basename(file));
  });
  const info = await stat(file).catch((error: NodeJS.ErrnoException) => {
    if (error.code !== 'ENOENT') throw error;
    return undefined;
  });
  return { path: process.platform === 'win32' ? resolved.toLowerCase() : resolved, info };
}

function sameFile(a: Awaited<ReturnType<typeof fileIdentity>>, b: Awaited<ReturnType<typeof fileIdentity>>) {
  return (
    a.path === b.path ||
    !!(a.info && b.info && a.info.ino !== 0 && a.info.ino === b.info.ino && a.info.dev === b.info.dev)
  );
}

process.exitCode = await main(process.argv.slice(2));
