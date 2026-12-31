import { getQuickJSWASMModule, type QuickJSHandle } from '@cf-wasm/quickjs';
import { z } from 'zod';
import { MAX_ACTIONS, MAX_REQUEST_BYTES, nextStepSchema, parseRange, type Selection } from '../shared/contracts';
import { validateGeneratedPlan } from './generated-plan';
import type { TableOutput } from './table-output';

const programSchema = z.object({ message: z.string().min(1).max(16000), script: z.string().min(1).max(32000), actions: z.array(z.never()).length(0).optional(), nextStep: nextStepSchema.optional() }).strict();

// These helpers live entirely inside QuickJS. They build data; none has a host callback.
const helpers = `
const sheet = JSON.parse(inputJSON), values = sheet.values, formulas = sheet.formulas;
const rows = values.length, cols = values[0].length;
const actions = [];
function address(row, col) {
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(col) || row < 0 || col < 0 || row >= 1048576 || col >= 16384) throw Error('Invalid cell');
  let name = '';
  for (let n = col + 1; n > 0; n = Math.floor((n-1)/26)) name = String.fromCharCode(65 + (n-1)%26) + name;
  return name + (row+1);
}
function cell(row=0, col=0) { return address(sheet.startRow+row, sheet.startCol+col); }
function range(row, col, height, width) {
  if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1) throw Error('Invalid dimensions');
  const first = cell(row,col);
  return height === 1 && width === 1 ? first : first + ':' + cell(row+height-1,col+width-1);
}
function emit(action) {
  if (actions.length >= ${MAX_ACTIONS}) throw Error('Too many operations');
  actions.push(action); return action.range;
}
function put(kind, cells, row, col, label) {
  if (!Array.isArray(cells) || !cells.length || !Array.isArray(cells[0]) || !cells[0].length || cells.length*cells[0].length > 2000 || cells.some(r => !Array.isArray(r) || r.length !== cells[0].length)) throw Error('Write a rectangular matrix of up to 2,000 cells');
  return emit({kind, label, range:range(row,col,cells.length,cells[0].length), cells});
}
function write(cells, row=0, col=0, label='Write values') { return put('values', cells, row, col, label); }
function writeFormulas(cells, row=0, col=0, label='Write formulas') { return put('formulas', cells, row, col, label); }
function format(range, format, label='Format cells') { return emit({kind:'format', range, format, label}); }
function table(range, label='Create Excel table') { return emit({kind:'table', range, label}); }
function chart(chartType, title, range, categories, series) { return emit({kind:'chart', label:title, chartType, title, range, categories, series}); }
function pivot(range, rows, measures, columns=[], label='Create PivotTable') { return emit({kind:'pivot', label, range, rows, columns, measures}); }
`;

// Return only known diagnostics. A guest can throw cell contents or a huge object.
function scriptDiagnostic(name: string, message: string) {
  if (message === 'Write a rectangular matrix of up to 2,000 cells') return 'write and writeFormulas expect a 2-D array first. Every row must have the same width, up to 2,000 cells total.';
  if (message === 'Invalid cell' || message === 'Invalid dimensions') return 'Use integer offsets relative to the shared range and positive integer dimensions. An A1 address is not a row offset.';
  if (message === 'Too many operations') return 'The script exceeded eight operations. Batch the rows into one write.';
  if (name === 'ReferenceError') return 'The script referenced an undefined or uninitialized variable. Use only the documented helpers and inputs.';
  if (name === 'SyntaxError') return 'The script is not a valid JavaScript function body.';
  if (name === 'TypeError') return 'A worksheet operation used a value of the wrong type. Check helper arguments and array indexes.';
  if (name === 'InternalError') return 'The worksheet script hit an interpreter limit. Use a smaller, bounded computation.';
  return 'The worksheet script stopped before it produced a plan.';
}

export async function runWorksheetProgram(input: unknown, snapshot: Selection, signal: AbortSignal, tableOutput: TableOutput) {
  const program = programSchema.parse(input);
  const engine = await getQuickJSWASMModule();
  signal.throwIfAborted();
  const runtime = engine.newRuntime();
  try {
    runtime.setMemoryLimit(16 * 1024 * 1024);
    runtime.setMaxStackSize(256 * 1024);
    // The instruction budget works even on Workers whose clock is fixed between I/O.
    const deadline = Date.now() + 250;
    let interrupts = 0;
    runtime.setInterruptHandler(() => ++interrupts > 256 || Date.now() > deadline || signal.aborted);
    const vm = runtime.newContext();
    try {
      const origin = parseRange(snapshot.address);
      const data = vm.newString(JSON.stringify({ ...snapshot, scope: snapshot.scope ?? 'selection', startRow: origin.startRow, startCol: origin.startCol }));
      try { vm.setProp(vm.global, 'inputJSON', data); } finally { data.dispose(); }
      const body = /^\s*```(?:javascript|js)?[ \t]*\r?\n([\s\S]*?)\r?\n```\s*$/i.exec(program.script)?.[1] ?? program.script;
      const source = `"use strict";\n${helpers}\nconst result = (() => {\n${body}\n})();\nJSON.stringify({message: actions.length || result === undefined ? ${JSON.stringify(program.message)} : result, actions});`;
      const result = vm.evalCode(source, 'worksheet.js', { type: 'global' });
      if (result.error) {
        const error = result.error;
        try {
          const field = (key: string) => {
            if (vm.typeof(error) !== 'object' || vm.eq(error, vm.null)) return '';
            return vm.getProp(error, key).consume((value: QuickJSHandle) => {
              if (vm.typeof(value) !== 'string') return '';
              const length = vm.getProp(value, 'length').consume((size: QuickJSHandle) => vm.getNumber(size));
              return length <= 160 ? vm.getString(value) : '';
            });
          };
          throw new Error(scriptDiagnostic(field('name'), field('message')));
        } finally { error.dispose(); }
      }
      try {
        if (vm.typeof(result.value) !== 'string') throw new Error('The worksheet script did not return a plan.');
        const text = vm.getString(result.value);
        if (text.length > MAX_REQUEST_BYTES || new TextEncoder().encode(text).length > MAX_REQUEST_BYTES) throw new Error('The generated worksheet plan exceeds 2 MB.');
        const plan = JSON.parse(text);
        if (program.nextStep) plan.nextStep = program.nextStep;
        return validateGeneratedPlan(plan, snapshot, tableOutput);
      } finally { result.value.dispose(); }
    } finally { vm.dispose(); }
  } finally { runtime.dispose(); }
}

export const PROGRAM_INSTRUCTION = `Only when computation or many repeated rows are needed, return JSON {"message":"Short description of the result or proposed edits.","script":"JavaScript function body here"}, without actions or calculations. JavaScript runs in a private calculation sandbox on the attached snapshot, never in Excel. Use ordinary loops, array methods, strings and arithmetic to generate, clean, filter, sort, group or reshape rows. No Office/Excel globals, network, imports, async work or external tools. For read-only analysis a script may return a plain text answer; for edits call helpers and omit return. The helper return values are range addresses, not response messages.
Available inputs: values and formulas (2-D arrays), rows, cols, sheet.address and sheet.scope. All row/column offsets are zero-based RELATIVE to the top left of the shared rectangle, even if the address is BI12. cell(row,col) returns its A1 address. range(row,col,height,width) returns an A1 rectangle. write(matrix,row=0,col=0,label?) and writeFormulas(matrix,row=0,col=0,label?) infer dimensions and return the written range. format(address,formatObject,label?) and chart(type,title,sourceAddress,categoriesAddress,[{name,range}]) stage operations in order. Write data before charting it. Chart numeric values must already be known (not freshly written formulas). Use at most eight operations: batch rows into a single rectangular write. Do not flatten existing formulas into values unless requested.
pivot(sourceAddress,rowFields,[{field,aggregate}],columnFields=[],label?) stages a native PivotTable on its own new sheet. Specify exact source headers. For example pivot(sheet.address,['Region'],[{field:'Revenue',aggregate:'sum'}]).
For example, on a blank selection with room for two columns and three rows, a script for sample data plus a chart could be: const a=write([['Month','Units'],['Jan',8],['Feb',12]]); chart('column','Sample units',a,range(1,0,2,1),[{name:'Units',range:range(1,1,2,1)}]); Choose headers, data and dimensions to suit the actual request. When a user explicitly requests example/sample/mock data, GENERATE fictional rows even on a completely blank sheet. Usually fill the selected rectangle if appropriate; keep whole-sheet examples modest. If creating beside existing data, pick an empty destination. Do not invent real observations for analysis.`;
