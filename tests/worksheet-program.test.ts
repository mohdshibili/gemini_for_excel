import { describe, expect, it, vi } from 'vitest';
import { generateAnswer } from '../server/gemini';
import { runWorksheetProgram } from '../server/worksheet-program';
import { chartData, sourceSnapshot, type Selection } from '../shared/contracts';
import { needsFormulaReview } from '../src/auto-apply';
import { DemoWorkbook } from '../src/workbook';

const blank = Array.from({ length: 12 }, () => Array<string>(7).fill(''));
const snapshot: Selection = { sheetId: '1', sheetName: 'Sheet1', address: 'BI12:BO23', values: blank, formulas: blank };
const signal = new AbortController().signal;
const program = (script: string, source = snapshot) => runWorksheetProgram({ message: 'Worksheet plan', script }, source, signal);
const sample = `const data = [['Order','Customer','Region','Item','Units','Price','Total']];
for (let i=1;i<rows;i++) data.push([i,'Customer '+i,'North','Lamp',i,5,i*5]);
const dest = write(data); table(dest); format(range(0,0,1,cols),{bold:true});
chart('bar','Totals',dest,range(1,0,rows-1,1),[{name:'Total',range:range(1,6,rows-1,1)}]);`;
const reply = (step: unknown) => Response.json({ status: 'completed', steps: [{ type: 'model_output', content: [{ type: 'text', text: JSON.stringify(step) }] }] });

describe('Worksheet programs', () => {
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
    expect((await generateAnswer(request,'test','gemini-test',signal,fetcher)).actions).toHaveLength(4);
    const second = JSON.parse(JSON.parse(String(fetcher.mock.calls[1][1]?.body)).input);
    expect(second.validation_feedback.reason).toMatch(/outside the attached range/);
    expect(second.workbook_context.address).toBe('BI12:BO23');
    const invalid = vi.fn<typeof fetch>(async () => reply(bad));
    await expect(generateAnswer(request,'test','gemini-test',signal,invalid)).rejects.toThrow('Automatic correction');
    expect(invalid).toHaveBeenCalledTimes(2);
    invalid.mockClear();
    await expect(generateAnswer({...request,selection:null},'test','gemini-test',signal,invalid)).rejects.toThrow('needs shared cells');
    expect(invalid).toHaveBeenCalledOnce();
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
