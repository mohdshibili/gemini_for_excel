import { columnName, parseRange, type Cell } from '../shared/contracts';
import { checkUndoTarget, isFormulaInput, type CellBackup } from './change-report';

export class UnconfirmedWrite extends Error {}

// Undo is for scalar cell contents. Do not recreate a table column, a spill, a merged
// range or a rich data type from its displayed value. Ordinary Apply still supports older hosts.
async function readTargets(context: Excel.RequestContext, sheet: Excel.Worksheet, blocks: CellBackup[]) {
  const targets = blocks.map(block => {
    const range = sheet.getRange(block.written.range);
    range.load('values,formulas,valueTypes,hasSpill,savedAsArray');
    const tables = range.getTables(false);
    tables.load('items/name');
    return { block, range, tables, merged: range.getMergedAreasOrNullObject() };
  });
  await context.sync();
  const plain = new Set(['Empty', 'String', 'Integer', 'Double', 'Boolean']);
  const result = [];
  const ambiguous: { row: boolean[]; col: number; flag: Excel.FunctionResult<boolean> }[] = [];
  for (const { block, range, tables, merged } of targets) {
    if (range.hasSpill !== false || range.savedAsArray !== false || !merged.isNullObject || tables.items.length) return null;
    const flags: boolean[][] = [];
    for (const [r, inputs] of range.formulas.entries()) {
      const row: boolean[] = [];
      for (const [c, input] of inputs.entries()) {
        const value = range.values[r][c], type = range.valueTypes[r][c];
        const formula = isFormulaInput(input, value);
        if ((!plain.has(type) && !(type === 'Error' && formula)) || (type === 'String' && input === '')) return null;
        row.push(formula);
        // A literal '=A1' and a formula returning its own spelling can look identical.
        if (typeof input === 'string' && input.startsWith('=') && input === value) {
          const flag = context.workbook.functions.isFormula(range.getCell(r, c));
          flag.load('value');
          ambiguous.push({ row, col: c, flag });
        }
      }
      flags.push(row);
    }
    result.push({ block, range, flags });
  }
  if (ambiguous.length) {
    await context.sync();
    for (const {row, col, flag} of ambiguous) {
      if (typeof flag.value !== 'boolean') return null;
      row[col] = flag.value;
    }
  }
  return result;
}

export async function captureExcelUndo(context: Excel.RequestContext, sheet: Excel.Worksheet, blocks: CellBackup[]) {
  if (!blocks.length || !Office.context.requirements.isSetSupported('ExcelApi', '1.13')) return false;
  let targets;
  try { targets = await readTargets(context, sheet, blocks); }
  catch { return false; } // Undo is optional; an unsupported range must not disable normal Apply.
  if (!targets) return false;
  for (const { range, block, flags } of targets) {
    if (JSON.stringify(range.formulas) !== JSON.stringify(block.formulas) || JSON.stringify(range.values) !== JSON.stringify(block.values)) {
      throw new Error('These cells have changed since the proposal. Ask again to use the latest data.');
    }
    block.wasFormula = flags;
  }
  return true;
}

export async function undoInExcel(sheetId: string, blocks: CellBackup[]) {
  await Excel.run(async context => {
    const sheet = context.workbook.worksheets.getItem(sheetId);
    const targets = await readTargets(context, sheet, blocks);
    if (!targets) throw new Error('These cells are no longer plain worksheet cells. No cells were restored.');
    for (const { block, range, flags } of targets) checkUndoTarget(block, range.values, range.formulas, flags);

    try {
      for (const { block, range } of targets) {
        // The formulas setter accepts a mixed rectangle. Quote all nonempty text constants,
        // including date-like text, leading zeroes, apostrophes and formula-looking literals.
        range.formulas = block.formulas.map((row, r) => row.map((input: Cell, c) =>
          !block.wasFormula[r][c] && typeof input === 'string' && input !== '' ? `'${input}` : input));
      }
      await context.sync();
      const restored = await readTargets(context, sheet, blocks);
      if (!restored) throw new Error('Excel returned an unexpected cell type.');
      for (const { block, range, flags } of restored) {
        const start = parseRange(block.written.range);
        block.formulas.forEach((row, r) => row.forEach((input, c) => {
          if (range.formulas[r][c] !== input || flags[r][c] !== block.wasFormula[r][c]) {
            throw new Error(`${columnName(start.startCol + c)}${start.startRow + r + 1} did not match its original contents.`);
          }
        }));
      }
    } catch (error) {
      throw new UnconfirmedWrite(`Excel could not confirm Undo. Check the workbook before editing again. ${error instanceof Error ? error.message : ''}`);
    }
  });
}
