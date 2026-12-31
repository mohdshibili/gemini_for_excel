import { describe, expect, it, vi } from 'vitest';
import { generateAnswer } from '../server/gemini';
import { validateGeneratedPlan } from '../server/generated-plan';
import { tableOutputFor } from '../server/table-output';
import { runWorksheetProgram } from '../server/worksheet-program';
import { chartData, parseRange, sourceSnapshot, validateAnswer, type Selection } from '../shared/contracts';
import { calendarDate, dateSerial } from '../shared/excel-dates';
import { needsFormulaReview } from '../src/auto-apply';
import { DemoWorkbook } from '../src/workbook';

const blank = Array.from({ length: 12 }, () => Array<string>(7).fill(''));
const snapshot: Selection = { sheetId: '1', sheetName: 'Sheet1', dateSystem: '1900', address: 'BI12:BO23', values: blank, formulas: blank };
const signal = new AbortController().signal;
const program = (script: string, source = snapshot) => runWorksheetProgram({ message: 'Worksheet plan', script }, source, signal, 'excel-table');
const sample = `const data = [['Order','Customer','Region','Item','Units','Price','Total']];
for (let i=1;i<rows;i++) data.push([i,'Customer '+i,'North','Lamp',i,5,i*5]);
const dest = write(data); table(dest); format(range(0,0,1,cols),{bold:true});
chart('bar','Totals',dest,range(1,0,rows-1,1),[{name:'Total',range:range(1,6,rows-1,1)}]);`;
const reply = (step: unknown) => Response.json({ status: 'completed', steps: [{ type: 'model_output', content: [{ type: 'text', text: JSON.stringify(step) }] }] });

describe('Ordinary cells or an Excel Table', () => {
  it.each([
    'Create a table of sales', 'Make a formatted table of sales', 'Generate sample data',
    'Create a summary table from the existing Excel Table', 'Give me a table, but don’t convert it into an Excel Table',
    'Use plain rows instead of an Excel Table', 'Format this as a table, just plain rows and columns',
    'Explain how to create an Excel Table', 'Create a PivotTable',
  ])('does not authorize a new Excel Table for %j', prompt => {
    expect(tableOutputFor(prompt)).toBe('cells');
  });

  it.each([
    'Create an Excel Table', 'Give me a structured table', 'Use an Excel Table for the sales data',
    'Convert this plain range into a table', 'Format as Table', 'Use Ctrl+T on this selection',
  ])('allows a native table for %j', prompt => {
    expect(tableOutputFor(prompt)).toBe('excel-table');
  });

  it('does not inherit table creation from previous messages or require unique headers in a plain range', async () => {
    const cells = [['Reading', 'Reading'], [1, 2]];
    const fetcher = async () => reply({ message: 'A native table with filters.', actions: [{ kind: 'table', startCell: 'BJ14', cells }] });
    const answer = await generateAnswer({ prompt: 'Now write two readings side by side', selection: snapshot, history: [{ role: 'user', text: 'Create an Excel Table' }] }, 'test', 'gemini-test', signal, fetcher);
    expect(answer.actions).toEqual([{ kind: 'values', range: 'BJ14:BK15', label: 'Write values', cells }]);
    expect(answer.message).not.toMatch(/filters|native table/i);
  });

  it('replans an object-only response or a dependent structured formula before offering any edits', async () => {
    const cells = [['Item', 'Qty'], ['Pen', 3]];
    const table = { kind: 'table', range: 'BJ14:BK15' };
    for (const actions of [[table], [{ kind: 'values', startCell: 'BJ14', cells }, table, { kind: 'formulas', range: 'BL15', cells: [['=SUM(Table1[Qty])']] }]]) {
      const revised = { kind: 'values', label: 'Sample rows', startCell: 'BJ14', cells };
      const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(reply({ message: 'Table', actions })).mockResolvedValueOnce(reply({ message: 'Sample rows', actions: [revised] }));
      const answer = await generateAnswer({ prompt: 'Give me sample data', selection: snapshot, history: [] }, 'test', 'gemini-test', signal, fetcher);
      expect(fetcher).toHaveBeenCalledTimes(2);
      expect(answer.actions).toEqual([{ kind: 'values', label: 'Sample rows', range: 'BJ14:BK15', cells }]);
    }
  });
});

describe('Worksheet programs', () => {
  const emptySheet: Selection = { ...snapshot, scope: 'sheet', address: 'A1', values: [['']], formulas: [['']] };
  const invalidScript = { message: 'Generate rows', script: 'write("A1", [["Unit"],[2]])' };

  it('repairs with precise helper feedback and a direct data grid, inferring its bounds', async () => {
    const cells = [['Product', 'Units'], ['Boxes', 10], ['Pens', 6]];
    const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(reply(invalidScript)).mockResolvedValueOnce(reply({ message: 'Example inventory', actions: [{ kind: 'values', label: 'Inventory', startCell: 'A1', cells }] }));
    const answer = await generateAnswer({ selection: emptySheet, prompt: 'create a sample data', history: [] }, 'test', 'gemini-test', signal, fetcher);
    const repair = JSON.parse(JSON.parse(String(fetcher.mock.calls[1][1]?.body)).input).validation_feedback;
    expect(repair.reason).toContain('2-D array first');
    expect(answer.actions).toEqual([{ kind: 'values', label: 'Inventory', range: 'A1:B3', cells }]);
  });

  it('does not replace a tailored, contextual, nonempty, or selection request with built-in sample data', async () => {
    const request = { selection: emptySheet, prompt: 'create a sample data', history: [] };
    for (const input of [{ ...request, prompt: 'create a sample data set of 100 invoices' }, { ...request, history: [{ role: 'user' as const, text: 'Use the inventory columns we discussed' }] }, { ...request, selection: snapshot }, { ...request, selection: { ...emptySheet, formulas: [['=""']] } }]) {
      const invalid = vi.fn<typeof fetch>(async () => reply(invalidScript));
      await expect(generateAnswer(input, 'test', 'gemini-test', signal, invalid)).rejects.toThrow('Automatic correction');
    }
    const limited = vi.fn<typeof fetch>(async () => new Response(null, { status: 429 }));
    await expect(generateAnswer(request, 'test', 'gemini-test', signal, limited)).rejects.toMatchObject({ status: 429 });
  });

  it('checks inferred writes against selection, rectangle, and Excel limits, without relaxing explicit ranges', async () => {
    const action = { kind: 'values', label: 'Data', startCell: 'BI12', cells: [[1, 2], [3, 4]] };
    for (const edit of [{ ...action, startCell: 'BO23' }, { ...action, startCell: 'XFD1048576' }, { ...action, cells: [[1], [2, 3]] }, { ...action, range: 'BI12' }]) {
      const fetcher = vi.fn<typeof fetch>(async () => reply({ message: 'Rows', actions: [edit] }));
      await expect(generateAnswer({ selection: snapshot, prompt: 'Write rows', history: [] }, 'test', 'gemini-test', signal, fetcher)).rejects.toThrow('Automatic correction');
    }
  });

  it('supplies preview labels for script actions without converting their cell contents or format options', async () => {
    const script = `const dest = write([['Item','Quantity'],['Pens',4]],0,0,null);
      format(dest,{autofitColumns:true},'   '); table(dest,{name:'Orders'});`;
    const answer = await program(script);
    expect(answer.actions.map(action => action.label)).toEqual(['Write values', 'Format cells', 'Create Excel table']);
    expect(answer.actions[0]).toMatchObject({ cells: [['Item', 'Quantity'], ['Pens', 4]], range: 'BI12:BJ13' });
    await expect(program(script.replace('autofitColumns:true', "autofitColumns:'yes'"))).rejects.toThrow();
  });

  it('repairs date strings and currency-formatted formula text before proposing a 20-row sales table', async () => {
    const headers = ['Date', 'Zone', 'Sales Person', 'Category', 'Type', 'Payment Type', 'Unit Price', 'Quantity', 'Total'];
    const inputs = Array.from({ length: 20 }, (_, i) => ['North', 'Alex', 'Office', 'Retail', 'Card', 1200 + i, 2]);
    const cells = [headers, ...inputs.map((row, i) => [`2023-01-${String(i + 2).padStart(2, '0')}`, ...row, `=G${i + 2}*H${i + 2}`])];
    const first = { message: 'Sales data', actions: [{ kind: 'table', startCell: 'A1', cells },
      { kind: 'format', range: 'I2:I21', format: { numberFormat: '$#,##0.00' } }] };
    const repair = { message: 'Sales with calculated totals', script: `const data = ${JSON.stringify(cells)};
      for (const row of data.slice(1)) { row[0] = {date:row[0]}; row[8] = {formula:row[8]}; }
      table(write(data)); format('I2:I21',{numberFormat:'$#,##0.00'});` };
    const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(reply(first)).mockResolvedValueOnce(reply(repair));
    const { actions } = await generateAnswer({ selection: emptySheet, prompt: 'Create a 20-row sales table with dates and totals', history: [] }, 'test', 'gemini-test', signal, fetcher);
    const reason = JSON.parse(JSON.parse(String(fetcher.mock.calls[1][1]?.body)).input).validation_feedback.reason;
    expect(reason).toContain('A2 is date text');
    expect(reason).toContain('I2 contains formula text');
    expect(actions[1]).toMatchObject({ kind: 'values', range: 'A2:A21', cells: inputs.map((_, i) => [44928 + i]) });
    expect(actions[2]).toMatchObject({ kind: 'format', range: 'A2:A21', format: { numberFormat: 'yyyy-mm-dd', autofitColumns: true } });
    expect(actions[4]).toMatchObject({ kind: 'formulas', range: 'I2:I21', cells: inputs.map((_, i) => [`=G${i + 2}*H${i + 2}`]) });
    expect(actions[5]).toMatchObject({ kind: 'format', range: 'I2:I21', format: { numberFormat: '$#,##0.00' } });
    expect(actions.some(action => action.kind === 'table')).toBe(false);
  });

  it('preserves existing table data and explicitly requested text at an offset address', async () => {
    const grid = [['Date', 'Total'], ['1/2/2023', '=G2*H2']];
    const existing: Selection = { ...snapshot, address: 'BI12:BJ13', values: grid, formulas: grid };
    await expect(program(`table(sheet.address)`, existing)).resolves.toMatchObject({ actions: [{ kind: 'table' }] });
    const mixed = `write(${JSON.stringify(grid)}); table('BI12:BJ13'); format('BI13:BJ13',{numberFormat:'@'});`;
    expect((await program(mixed)).actions[0]).toMatchObject({ kind: 'values', cells: grid });
    await expect(program(mixed + `format('BJ13',{numberFormat:'$#,##0.00'});`)).rejects.toThrow('BJ13 contains formula text');
    await expect(program(`write([['Formula example'],[{text:'=G2*H2'}]]); table('BI12:BI13');`)).resolves.toMatchObject({ actions: [{ kind: 'values' }, { kind: 'table' }] });
  });

  it('compiles the same typed matrix in direct JSON and scripts, with arbitrary labels or no headers', async () => {
    const row = [{ text: '00123' }, true, { text: '=1+2' }, { text: '3/4/25' }, 3.5, { date: '2024-02-29' }, { formula: '=BM14*2' }];
    const typed = [row, row];
    const direct = { message: 'Observations', actions: [{ kind: 'values', startCell: 'BI14', cells: typed }] };
    const answer = await generateAnswer({ selection: snapshot, history: [], prompt: 'Write observations' }, 'test', 'gemini-test', signal, async () => reply(direct));
    expect((await program(`write(${JSON.stringify(typed)},2);`)).actions).toEqual(answer.actions);
    expect(answer.actions).toMatchObject([
      { kind: 'values', range: 'BI14:BM15', cells: Array(2).fill(['00123', true, '=1+2', '3/4/25', 3.5]) },
      { kind: 'values', range: 'BN14:BN15', cells: [[45351], [45351]] },
      { kind: 'format', range: 'BN14:BN15' }, { kind: 'formulas', range: 'BO14:BO15', cells: [['=BM14*2'], ['=BM14*2']] },
    ]);
    expect(needsFormulaReview(answer.actions, snapshot)).toBe(false); // Only local arithmetic remains a formula.
    for (const headers of [['出発', '指標'], ['x', 'y']]) {
      const cells = [headers, [{ date: '2026-01-31' }, { formula: '=1+2' }]];
      const step = { message: 'Records', actions: [{ kind: 'table', startCell: 'BI12', cells }] };
      const table = await generateAnswer({ selection: snapshot, history: [], prompt: 'Create a table' }, 'test', 'gemini-test', signal, async () => reply(step));
      expect(table.actions.map(action => action.kind)).toEqual(['values','values','format','formulas']);
    }
  });

  it('refuses invalid tags, invalid dates and expansions over the operation limit without proposing a partial edit', async () => {
    for (const value of [{ date: '2025-02-29' }, { date: '2/3/25' }, { date: '1899-12-30' }, { formula: '2+2' }, { formula: '=2+2', text: 'also text' }, { arbitrary: true }]) {
      await expect(program(`write([[3,${JSON.stringify(value)}]])`)).rejects.toThrow();
    }
    await expect(program(`write([[{formula:'=2'},{text:'q'},{date:'2025-02-28'}],[{text:'x'},{formula:'=2'},{text:'y'}],[{date:'2025-03-01'},{text:'z'},{formula:'=3'}]])`)).rejects.toThrow('at most 8');
    await expect(program(`write([['=1+2','2/3/25']])`)).rejects.toThrow(/BI12 contains formula text.*BJ12 is date text/);
  });

  it('respects both date systems, the Excel leap-day gap, and explicitly requested formula or text dates', async () => {
    expect(dateSerial('1900-02-28', '1900')).toBe(59);
    expect(dateSerial('1900-03-01', '1900')).toBe(61);
    expect(calendarDate(60, '1900')).toBe('1900-02-29');
    expect(dateSerial('1904-01-01', '1904')).toBe(0);
    expect(calendarDate(0, '1904')).toBe('1904-01-01');
    expect(calendarDate(43889, '1904')).toBe('2024-02-29');
    expect(calendarDate(45351, '1900')).toBe('2024-02-29');
    const fixed = `write([[{date:'1900-03-01'}]])`;
    await expect(program(fixed, { ...snapshot, dateSystem: '1904' })).rejects.toThrow('before the start');
    await expect(program(fixed, { ...snapshot, dateSystem: undefined })).rejects.toThrow('date system is unavailable');
    const { actions } = await program(`write([[{formula:'=DATE(2024,7,4)'},{text:'2024-07-04'}]])`);
    expect(actions).toMatchObject([{ kind: 'formulas', cells: [['=DATE(2024,7,4)']] }, { kind: 'values', cells: [['2024-07-04']] }]);
    expect(needsFormulaReview(actions, snapshot)).toBe(true);
  });

  it('preserves the value, formula and date positions across every 2-by-2 type layout', () => {
    const choices = [7, { formula: '=1+2' }, { date: '2024-11-03' }] as const;
    const expectedValues = [7, '=1+2', 45599];
    const top = parseRange('BK16');
    for (let layout = 0; layout < 3 ** 4; layout++) {
      const types = Array.from({ length: 4 }, (_, i) => Math.floor(layout / 3 ** i) % 3);
      const entries = types.map(type => choices[type]);
      const cells = [entries.slice(0, 2), entries.slice(2)];
      const plan = validateGeneratedPlan({ message: 'Grid', actions: [{ kind: 'values', startCell: 'BK16', cells }] }, snapshot, 'cells');
      const seen = new Set<number>(), dates = new Set<number>();
      for (const action of plan.actions) {
        const bounds = parseRange(action.range);
        for (let r = 0; r < bounds.rows; r++) for (let c = 0; c < bounds.cols; c++) {
          const i = (bounds.startRow - top.startRow + r) * 2 + bounds.startCol - top.startCol + c;
          if (action.kind === 'format') { dates.add(i); continue; }
          if (action.kind !== 'formulas' && action.kind !== 'values') throw Error('Unexpected grid operation');
          expect(seen.has(i)).toBe(false);
          seen.add(i);
          expect(action.kind).toBe(types[i] === 1 ? 'formulas' : 'values');
          expect(action.cells[r][c]).toBe(expectedValues[types[i]]);
        }
      }
      expect(seen).toEqual(new Set([0, 1, 2, 3]));
      expect(dates).toEqual(new Set(types.flatMap((type, i) => type === 2 ? [i] : [])));
    }
  });

  it('expands an anchored data table into a validated write and native table, keeping the supplied caption', async () => {
    const request = { selection: snapshot, prompt: 'Create an Excel Table for inventory', history: [] };
    const cells = [['Item', 'Quantity'], ['Pens', 4]];
    const action = { kind: 'table', startCell: 'BJ14', label: 'Inventory', cells };
    const run = (actions: unknown[], selection: Selection | null = snapshot) => generateAnswer({ ...request, selection }, 'test', 'gemini-test', signal,
      async () => reply({ message: 'Inventory records.', actions }));
    expect((await run([action])).actions).toEqual([
      { kind: 'values', range: 'BJ14:BK15', label: 'Write values', cells },
      { kind: 'table', range: 'BJ14:BK15', label: 'Inventory' },
    ]);
    expect((await run([{ kind: 'formulas', label: 'x'.repeat(161), startCell: 'BJ14', cells: [['=2*4']] }])).actions[0])
      .toEqual({ kind: 'formulas', label: 'Write formulas', range: 'BJ14', cells: [['=2*4']] });
    for (const bad of [{ ...action, startCell: 'BO23' }, { ...action, cells: [['Item', 'item'], ['Pens', 4]] },
      { ...action, startCell: undefined, range: 'BJ14:BK15' }, { ...action, range: 'BJ14:BK15' }, { ...action, kind: 'invented' }]) {
      await expect(run([bad])).rejects.toThrow('Automatic correction');
    }
    await expect(run([action], null)).rejects.toThrow('without an attached');
    const formats = Array(7).fill({ kind: 'format', range: 'BJ14', format: { bold: true } });
    await expect(run([action, ...formats])).rejects.toThrow('Automatic correction');
    await expect(run([...formats, ...formats])).rejects.toThrow('at most 8 operations');
  });

  it('applies a wider generated table below the browser sample and preserves its existing rows', async () => {
    const book = new DemoWorkbook(), before = await book.readSheet();
    const script = `const data=[['Date','Zone','Sales Person','Category','Type','Payment Type','Unit Price ($)','Quantity','Total']];
      for(let i=0;i<20;i++) data.push([46023+i,'West','Jules','Books','Retail','Card',7.5,i+1,7.5*(i+1)]);
      const dest=write(data,10,0); format(range(11,6,20,1),{numberFormat:'$#,##0.00'}); table(dest,true);`;
    const { actions } = await program(script, before);
    await expect(book.apply([...actions, { kind: 'format', label: 'Too far', range: 'U1', format: { bold: true } }], before)).rejects.toThrow('A1:T100');
    expect(book.visibleRows).toBe(20);
    expect(book.tables).toEqual([]);
    await book.apply(actions, before);
    expect(book.tables).toEqual(['A11:I31']);
    expect(book.data.slice(0, 9)).toEqual(before.values);
    expect([book.visibleRows, book.visibleColumns]).toEqual([31, 9]);
    book.select('I31');
    expect((await book.readSelection()).values).toEqual([[150]]);
    book.reset();
    expect([book.visibleRows, book.visibleColumns]).toEqual([20, 6]);
    expect(await book.readSheet()).toEqual(before);
  });

  it('validates PivotTable fields against staged values and rejects conflicting layouts and later source edits', async () => {
    const create = `const dest=write([['Region','Product','Units'],['North','Lamp',4]]); pivot(dest,['Region'],[{field:'Units',aggregate:'sum'}],['Product']);`;
    const answer = await program(create, emptySheet);
    expect(answer.actions[1]).toMatchObject({ kind: 'pivot', range: 'A1:C2', rows: ['Region'], columns: ['Product'], measures: [{ field: 'Units', aggregate: 'sum' }] });
    for (const script of [create.replace("field:'Units'", "field:'Unknown'"), create.replace("['Product']", "['Region']"), create.replace("'Lamp',4", "'Lamp','four'"), create + 'write([[5]],1,2);']) await expect(program(script, emptySheet)).rejects.toThrow();
    expect(() => validateAnswer(answer, null)).toThrow('without an attached');
    const book = new DemoWorkbook(), before = await book.readSheet();
    const demoPlan = await program(`write([['new']],10,0); pivot(sheet.address,['Region'],[{field:'Revenue',aggregate:'sum'}]);`, before);
    await expect(book.apply(demoPlan.actions, before)).rejects.toThrow('only previews');
    expect(await book.readSheet()).toEqual(before);
  });

  it('allows a PivotTable across the full shared sheet without expanding cell-write limits', async () => {
    const values = [['Month', 'Units'], ...Array.from({ length: 9999 }, () => ['January', 12])];
    const source: Selection = { ...emptySheet, address: 'A1:B10000', values, formulas: values };
    const answer = { message: 'Total units', actions: [{ kind: 'pivot', label: 'Unit totals', range: source.address, rows: ['Month'], measures: [{ field: 'Units', aggregate: 'sum' }] }] };
    expect(validateAnswer(answer, source).actions[0]).toMatchObject({ kind: 'pivot', range: source.address });
    expect(() => validateAnswer({ ...answer, actions: [{ kind: 'values', label: 'Too many cells', range: source.address, cells: values }] }, source)).toThrow();
  });

  it('uses the plan description for a returned write, accepts fenced script bodies, and does not relay thrown data', async () => {
    const answer = await program('```js\nreturn write([[1]]);\n```');
    expect(answer.message).toBe('Worksheet plan');
    expect(answer.actions[0].range).toBe('BI12');
    await expect(program('throw Error("private cell content")')).rejects.toThrow(/^The worksheet script stopped before it produced a plan\.$/);
  });

  it.each([['power-query-m', 'let Source = 1 in Source'], ['vba', 'Sub Example()\n  MsgBox "Sales"\nEnd Sub']])('returns %s as copy-only code, with no sheet required', async (language, code) => {
    const answer = { message: 'Editor draft', actions: [], draft: { language, code } };
    const fetcher = vi.fn<typeof fetch>(async () => reply(answer));
    expect(await generateAnswer({ selection: null, prompt: 'Draft code', history: [] }, 'test', 'gemini-test', signal, fetcher)).toEqual(answer);
    expect(() => validateAnswer({ ...answer, actions: [{ kind: 'values', label: 'Data', range: 'A1', cells: [[1]] }] }, emptySheet)).toThrow('manual use');
  });
  it('builds 84 selected cells, native table, header style and chart from a compact program', async () => {
    const { actions } = await program(sample);
    expect(actions.map(a => [a.kind, a.range])).toEqual([['values', 'BI12:BO23'], ['table', 'BI12:BO23'], ['format', 'BI12:BO12'], ['chart', 'BI12:BO23']]);
    const chart = actions[3];
    if (chart.kind !== 'chart') throw Error('Expected chart');
    expect(chartData(chart, sourceSnapshot(snapshot, chart.range, actions.slice(0, 3))).at(-1)).toEqual({ category: '11', values: [55] });
    expect(snapshot.values).toEqual(Array.from({ length: 12 }, () => Array(7).fill('')));
  });

  it('uses the same helpers to summarize real rows into a new destination and chart the result', async () => {
    const book = new DemoWorkbook(), original = await book.readSheet();
    const answer = await program(`const totals = new Map(); for(const row of values.slice(1)) totals.set(row[1],(totals.get(row[1])||0)+row[5]);
      const dest=write([['Region','Revenue'],...totals],10,0); table(dest); chart('column','Sales by region',dest,range(11,0,2,1),[{name:'Revenue',range:range(11,1,2,1)}]);`, original);
    await book.apply(answer.actions, original);
    expect(book.tables).toEqual(['A11:B13']);
    expect(book.data.slice(11,13).map(row => row.slice(0,2))).toEqual([['North',10530],['South',9540]]);
    expect(chartData(book.charts[0].action, book.charts[0].snapshot)[1].values).toEqual([9540]);
    expect(book.data.slice(0,9)).toEqual(original.values);
    expect((await program(`return 'Records: '+(rows-1);`, original))).toEqual({ message: 'Records: 8', actions: [] });
  });

  it('discards failed programs, bounds work and never exposes host APIs', async () => {
    expect((await program(`return [typeof fetch, typeof process, typeof Office, typeof Excel, typeof require, typeof document].join(',');`)).message).toBe(Array(6).fill('undefined').join(','));
    for (const script of ['while(true){}', 'write([[1],[1,2]])', 'write([[1]],0,7)', 'for(let i=0;i<9;i++) format(cell(),{bold:true});', 'write([[3]]); throw Error("unfinished")', 'table(write([["Same","same"],[1,2]]))']) await expect(program(script)).rejects.toThrow();
    expect((await program('write([[7]])')).actions[0]).toMatchObject({ cells: [[7]], range: 'BI12' });
  });

  it('repairs a rejected range once using the same snapshot, and never executes a plan in No cells', async () => {
    const request = { selection: snapshot, prompt: 'create a sample data table', history: [] };
    const bad = { message: 'Bad offset', script: 'write([[1]],0,7)' };
    const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(reply(bad)).mockResolvedValueOnce(reply({ message: 'Sample orders', script: sample }));
    expect((await generateAnswer(request,'test','gemini-test',signal,fetcher)).actions.map(action => action.kind)).toEqual(['values', 'format', 'chart']);
    const second = JSON.parse(JSON.parse(String(fetcher.mock.calls[1][1]?.body)).input);
    expect(second.validation_feedback.reason).toMatch(/outside the attached range/);
    expect(second.workbook_context.address).toBe('BI12:BO23');
    const invalid = vi.fn<typeof fetch>(async () => reply(bad));
    await expect(generateAnswer(request,'test','gemini-test',signal,invalid)).rejects.toThrow('Automatic correction');
    expect(invalid).toHaveBeenCalledTimes(3);
    invalid.mockClear();
    await expect(generateAnswer({...request,selection:null},'test','gemini-test',signal,invalid)).rejects.toThrow('needs shared cells');
    expect(invalid).toHaveBeenCalledTimes(3);
  });

  it('recovers from truncated output with a compact script', async () => {
    const fetcher = vi.fn<typeof fetch>().mockResolvedValueOnce(Response.json({output_text:'{"message":'})).mockResolvedValueOnce(reply({message:'Ready',script:sample}));
    const answer = await generateAnswer({selection:snapshot,prompt:'Create sample data',history:[]},'test','gemini-test',signal,fetcher);
    expect(answer.actions[0].range).toBe('BI12:BO23');
    expect(fetcher).toHaveBeenCalledTimes(2);
  });

  it('does not chart stale formula results after changing a possible precedent', async () => {
    const calculated: Selection = { ...snapshot, address:'A1:C2', values:[['Month','Units','Total'],['Jan',5,10]], formulas:[['Month','Units','Total'],['Jan',5,'=B2*2']] };
    await expect(program(`write([[12]],1,1); chart('column','Totals',sheet.address,'A2',[{name:'Total',range:'C2'}]);`, calculated)).rejects.toThrow('numbers only');
    expect((await program(`chart('column','Totals',sheet.address,'A2',[{name:'Total',range:'C2'}]);`, calculated)).actions).toHaveLength(1);
  });

  it('auto-applies only scalar local formulas and keeps other formula plans for review', () => {
    const reviews = (f: string) => needsFormulaReview([{kind:'formulas',label:'Compute',range:'BO23',cells:[[f]]}],snapshot);
    for (const formula of ['=$BJ$13*2.5','=(BO12+BJ13)/2','=-SUM(BI13:BI20)+BJ21']) expect(reviews(formula)).toBe(false);
    for (const formula of ['=SUM(BI13:BI24)','=A1','=Other!BI12','=INDIRECT("A1")','=BI12:BO23','=BI12 (BI13)','=WEBSERVICE("https://example.org")','=MyName']) expect(reviews(formula)).toBe(true);
  });
});
