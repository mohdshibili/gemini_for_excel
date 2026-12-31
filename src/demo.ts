import { type Action, type Answer, type ChatRequest, type Selection, columnName, contains, parseRange, sourceSnapshot } from '../shared/contracts';
import { calculateRange } from '../shared/range-stats';

export const agentExample = 'Calculate revenue for each row, then chart the results';

export function demoAnswer(prompt: string, selection: Selection | null, agent?: ChatRequest['agent']): Answer {
  if (/\b(?:power\s*query|vba|macros?)\b/i.test(prompt)) return { message: 'Connect Gemini in Settings to draft Power Query M or VBA for your task. You can copy the code into Excel’s editor; the task pane does not run it.', actions: [] };
  if (!selection) return { message: 'Choose Whole sheet or Selection to try the sample workbook. With your own API key, you can also ask general Excel questions in No cells mode.', actions: [] };
  const range = parseRange(selection.address);
  if (agent && prompt === agentExample) {
    if (!contains(range, parseRange('A1:F9'))) return { message: 'Share A1:F9 to try the two-step revenue example.', actions: [] };
    const sales = sourceSnapshot(selection, 'A1:F9', []);
    const [month, , , units, price, revenue] = sales.values[0];
    if (month !== 'Month' || units !== 'Units' || price !== 'Unit price' || revenue !== 'Revenue') return { message: 'This example needs the original sales headers in A1:F9. Reset the sample workbook or connect Gemini for a different layout.', actions: [] };
    if (!agent.completed.length) return { ...demoAnswer('Calculate revenue', sales), nextStep: 'Read F2:F9 after calculation and chart each row’s revenue.' };
    return demoAnswer('Create a column chart of revenue', sales);
  }
  if (/\bpivot\s*tables?\b/i.test(prompt)) {
    if (!selection.values[0].includes('Region') || !selection.values[0].includes('Revenue') || range.rows < 2) return { message: 'Choose Whole sheet to preview the local example: revenue by region. Connect Gemini for other layouts.', actions: [] };
    return { message: 'This local example groups revenue by region. Excel creates the interactive report on a new worksheet.', actions: [{ kind: 'pivot', label: 'Sample revenue by region', range: selection.address, rows: ['Region'], columns: [], measures: [{ field: 'Revenue', aggregate: 'sum' }] }] };
  }
  if (/compare revenue by region/i.test(prompt)) {
    const headers = selection.values[0];
    const revenue = headers.indexOf('Revenue');
    const region = headers.indexOf('Region');
    if (revenue < 0 || region < 0 || range.rows < 2) return { message: 'Include the Region and Revenue headers and their data rows, or switch to Whole sheet.', actions: [] };
    const dataColumn = (index: number) => `${columnName(range.startCol + index)}${range.startRow + 2}:${columnName(range.startCol + index)}${range.endRow + 1}`;
    const stats = calculateRange(selection, { range: dataColumn(revenue), groupBy: dataColumn(region) });
    if (!stats.count) return { message: 'There are no numeric revenue values in the shared rows.', actions: [] };
    const totals = stats.groups!.map((group) => `${group.label === '' ? '(blank)' : group.label}: ${group.sum.toLocaleString('en-US')}`).join('\n');
    return { message: `Revenue by region\n${totals}\n\nSource: ${selection.sheetName}!${stats.range}, grouped by ${stats.groupBy}.`, actions: [] };
  }
  if (/formulas?/i.test(prompt) && /highlight|colou?r|dark|distinguish/i.test(prompt)) {
    return { message: 'Formula results will appear in green text. Cell backgrounds and fixed values keep their existing formatting.', actions: [{ kind: 'format', label: 'Color formula text', range: selection.address, format: { highlightFormulas: true } }] };
  }
  if (/colou?r|format|style|bold/i.test(prompt)) {
    const header = `${columnName(range.startCol)}${range.startRow + 1}:${columnName(range.endCol)}${range.startRow + 1}`;
    return { message: 'Here is a soft green fill with a dark, contrasting header. Review the styles below, then apply them. All cell values and formulas are preserved.', actions: [
      { kind: 'format', label: 'Soft green body', range: selection.address, format: { fillColor: '#E8F3EC', fontColor: '#173F2D' } },
      { kind: 'format', label: 'Contrasting header', range: header, format: { fillColor: '#215B41', fontColor: '#FFFFFF', bold: true } },
    ] };
  }
  if (/chart|graph|plot/i.test(prompt)) {
    const rows = selection.values.slice(1);
    const numericColumns = selection.values[0].map((_, col) => col).filter((col) => rows.length && rows.every((row) => typeof row[col] === 'number'));
    if (!numericColumns.length || rows.length > 200) return { message: 'Select a header row and up to 200 data rows with a label column and numeric values, then ask for a chart. Try A1:F9 in the sample workbook.', actions: [] };
    const valueCol = numericColumns.at(-1)!;
    const categoryCol = selection.values[0].findIndex((_, col) => !numericColumns.includes(col));
    if (categoryCol < 0) return { message: 'Include a label column as well as numeric values to try a sample chart.', actions: [] };
    const address = (col: number) => `${columnName(range.startCol + col)}${range.startRow + 2}:${columnName(range.startCol + col)}${range.endRow + 1}`;
    const chartType = /pie/i.test(prompt) ? 'pie' : /line/i.test(prompt) ? 'line' : /bar/i.test(prompt) ? 'bar' : 'column';
    if (chartType === 'pie' && (rows.some((row) => Number(row[valueCol]) < 0) || !rows.some((row) => Number(row[valueCol]) > 0))) return { message: 'A pie chart needs nonnegative values with at least one positive value. Try a column or line chart for this selection.', actions: [] };
    const name = String(selection.values[0][valueCol]);
    return { message: `Here is a ${chartType} chart of ${name.toLowerCase()} for each selected row. Repeated labels are separate observations, not combined totals. Choose “Create chart” to add it to the sample workbook.`, actions: [{ kind: 'chart', label: `Chart ${name.toLowerCase()}`, range: selection.address, chartType, title: `${name} by ${String(selection.values[0][categoryCol]).toLowerCase()}`, categories: address(categoryCol), series: [{ name, range: address(valueCol) }] }] };
  }
  if (/formula|revenue|calculate/i.test(prompt) && !/summari|explain|insight/i.test(prompt)) {
    if (range.startCol <= 3 && range.endCol >= 5 && range.startRow <= 1 && range.endRow >= 8) {
      return { message: 'Revenue is units multiplied by unit price. These formulas will replace the fixed revenue values in F2:F9, so revenue updates when those inputs change.\n\nReview the 8 formulas below, then apply them to the sample sheet.', actions: [{ label: 'Calculate revenue from units × price', range: 'F2:F9', kind: 'formulas', cells: Array.from({ length: 8 }, (_, i) => [`=D${i + 2}*E${i + 2}`]) }] };
    }
    return { message: 'Select A1:F9 with “Select sample data” to try the revenue formula example. Connect your Gemini API key for formulas tailored to any selection.', actions: [] };
  }
  if (/clean|trim/i.test(prompt)) {
    const actions: Action[] = [];
    selection.values.forEach((row, ri) => row.forEach((value, ci) => {
      const formula = selection.formulas[ri][ci];
      if (typeof value !== 'string' || value.trim() === value || (typeof formula === 'string' && formula.startsWith('=') && formula !== value)) return;
      actions.push({ label: 'Trim extra spaces', range: `${columnName(range.startCol + ci)}${range.startRow + ri + 1}`, kind: 'values', cells: [[value.trim()]] });
    }));
    return { message: actions.length ? 'Here is a whitespace cleanup for up to 8 text cells. Numeric cells and formulas are preserved. Connect Gemini for more extensive cleanup.' : 'The selected sample cells are already tidy: no extra whitespace was found. Numeric values and formulas were left alone.\n\nConnect your Gemini API key for custom cleanup, consistent formatting, and help with your own data.', actions: actions.slice(0, 8) };
  }
  const numbers = selection.values.flat().filter((cell): cell is number => typeof cell === 'number');
  const count = selection.values.flat().filter((cell) => cell !== '').length;
  return { message: `The selection ${selection.sheetName}!${selection.address} contains ${count} populated cells, including ${numbers.length} numeric values.\n\nIn this sample, each row records a month, region, product, units sold, unit price, and revenue. Try “Calculate revenue” to turn the fixed revenue values into formulas.\n\nThis is a local sample response. Connect Gemini in Settings for real analysis, custom formulas, and answers to your own questions.`, actions: [] };
}
