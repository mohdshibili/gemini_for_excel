import { describe, expect, it } from 'vitest';
import { literalCell, parseRange, requestSchema, validateAnswer, type Selection } from '../shared/contracts';
import { DemoWorkbook } from '../src/workbook';

const selection: Selection = { sheetId: 'id', sheetName: 'Sales', address: 'B2:C3', values: [[1, 2], [3, 4]], formulas: [[1, 2], [3, 4]] };
const action = { label: 'Update', kind: 'values', range: 'B2:B3', cells: [[10], [20]] };
describe('Workbook boundaries', () => {
  it('accepts absolute references and the last Excel cell', () => {
    expect(parseRange('$B$2:$C$3')).toMatchObject({ startRow: 1, startCol: 1, rows: 2, cols: 2 });
    expect(parseRange('XFD1048576')).toMatchObject({ startRow: 1048575, startCol: 16383 });
  });
  it.each(['A0', 'XFE1', 'A1048577', 'B2:A1', 'Sheet1!A1', 'A1,A3', 'A:A', '=WEBSERVICE("url")'])('rejects unsupported range %s', (range) => expect(() => parseRange(range)).toThrow());
  it('rejects mismatched matrices and overlarge input selections', () => {
    expect(requestSchema.safeParse({ prompt: 'hi', selection: { ...selection, values: [[1]] } }).success).toBe(false);
    expect(requestSchema.safeParse({ prompt: 'hi', selection: { ...selection, address: 'A1:XFD1000' } }).success).toBe(false);
    expect(requestSchema.safeParse({ prompt: 'hi', selection: { ...selection, address: 'Sheet1!A1' } }).success).toBe(false);
  });
  it('accepts proposals contained in the attached range', () => expect(validateAnswer({ message: 'OK', actions: [action] }, selection).actions).toHaveLength(1));
  it('rejects writes outside selection, without selection, overlapping, or ragged', () => {
    for (const actions of [[{ ...action, range: 'A2:A3' }], [action, action], [{ ...action, cells: [[1, 2], [3]] }]]) {
      expect(() => validateAnswer({ message: 'OK', actions }, selection)).toThrow();
    }
    expect(() => validateAnswer({ message: 'OK', actions: [action] }, null)).toThrow();
    expect(() => validateAnswer({ message: 'OK', actions: [{ ...action, kind: 'formulas', cells: [['hello'], [2]] }] }, selection)).toThrow();
  });
  it('escapes formula-like literal text without changing real numbers', () => {
    expect(['=1+1', '+cmd', '-text', '@SUM(1)', "'text"].map(literalCell)).toEqual(["'=1+1", "'+cmd", "'-text", "'@SUM(1)", "''text"]);
    expect(literalCell(-42)).toBe(-42);
    expect(literalCell('normal')).toBe('normal');
  });
  it('pins proposals to original cells, even if selection moves, and rejects stale writes', async () => {
    const book = new DemoWorkbook();
    const snapshot = await book.readSelection();
    const answer = validateAnswer({ message: 'OK', actions: [{ label: 'Revenue', range: 'F2', kind: 'formulas', cells: [['=D2*E2']] }] }, snapshot);
    book.select('A20');
    await book.apply(answer.actions, snapshot);
    expect(book.data[1][5]).toBe(1890);
    expect(book.formulas[1][5]).toBe('=D2*E2');
    expect(book.address).toBe('A20');
    await expect(book.apply(answer.actions, snapshot)).rejects.toThrow('changed since');
  });
});
