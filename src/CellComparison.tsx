import { useRef, useState } from 'react';
import { parseRange, type Cell } from '../shared/contracts';
import type { ChangeReport } from './change-report';

const pageSize = 12;

function content(value: Cell, formula: boolean) {
  if (formula) return <code>{String(value)}</code>;
  if (value === '') return <span className="blank-cell">(blank)</span>;
  return typeof value === 'string' ? JSON.stringify(value) : String(value);
}

export function CellComparison({ report, sheet, verified, expanded, displayDate }: { report: ChangeReport; sheet: string; verified: boolean; expanded: boolean; displayDate: (value: Cell, row: number, col: number) => string | undefined }) {
  const [page, setPage] = useState(0);
  const heading = useRef<HTMLElement>(null);
  const goTo = (next: number) => {
    setPage(next);
    heading.current?.scrollIntoView({ block: 'nearest' });
  };
  const start = page * pageSize, end = Math.min(start + pageSize, report.changed);
  const cellLabel = report.checked === 1 ? 'cell' : 'cells';
  const summary = verified ? `${report.checked} ${cellLabel} verified · ${report.changed} changed` : report.changed ? `Compare ${report.changed} cell ${report.changed === 1 ? 'change' : 'changes'}` : 'Cell contents already match';
  return <details className="change-report" open={expanded}>
    <summary ref={heading}>{summary}</summary>
    {report.changed > 0 && <div className="proposal-table-scroll"><table className="proposal-table comparison-table">
      <caption className="sr-only">{sheet}: changes {start + 1} to {end} of {report.changed}</caption>
      <thead><tr><th scope="col">Cell</th><th scope="col">Before</th><th scope="col">{verified ? 'After' : 'Proposed'}</th></tr></thead>
      <tbody>{report.changes.slice(start, end).map(change => {
        const { startRow, startCol } = parseRange(change.address);
        return <tr key={change.address}>
          <th scope="row">{change.address}</th><td className={change.beforeFormula ? 'formula-cell' : undefined}>{content(change.before, change.beforeFormula)}</td><td className={change.afterFormula ? 'formula-cell' : undefined}>{displayDate(change.after, startRow, startCol) ?? content(change.after, change.afterFormula)}</td>
        </tr>;
      })}</tbody>
    </table></div>}
    {report.changed > pageSize && <div className="change-pages">
      <button className="text-button" disabled={page === 0} onClick={() => goTo(page - 1)}>Previous</button>
      <span aria-live="polite">{start + 1}–{end} of {report.changed}</span>
      <button className="text-button" disabled={end >= report.changed} onClick={() => goTo(page + 1)}>Next</button>
    </div>}
    {report.checked > report.changed && <p className="report-note">{report.checked - report.changed} of {report.checked} cells already matched.</p>}
  </details>;
}
