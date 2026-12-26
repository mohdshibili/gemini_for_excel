import { z } from 'zod';
import { contains, parseRange, type Cell, type Selection } from './contracts';

export const calculationSchema = z.object({
  range: z.string().min(1).max(30),
  groupBy: z.string().min(1).max(30).optional(),
}).strict();
export type Calculation = z.infer<typeof calculationSchema>;

function emptyStats() {
  return { count: 0, skipped: 0, sum: 0, min: null as number | null, max: null as number | null };
}

function include(stats: ReturnType<typeof emptyStats>, value: Cell) {
  if (typeof value !== 'number') { stats.skipped++; return; }
  stats.count++;
  stats.sum += value;
  if (!Number.isFinite(stats.sum)) throw new Error('The total exceeds the supported numeric range.');
  stats.min = stats.min === null ? value : Math.min(stats.min, value);
  stats.max = stats.max === null ? value : Math.max(stats.max, value);
}

function finish(stats: ReturnType<typeof emptyStats>) {
  return { ...stats, average: stats.count ? stats.sum / stats.count : null };
}

// This tool has access only to the immutable snapshot shared for the current request.
export function calculateRange(snapshot: Selection, { range, groupBy }: Calculation) {
  const shared = parseRange(snapshot.address);
  const data = parseRange(range);
  const labels = groupBy ? parseRange(groupBy) : null;
  if (!contains(shared, data) || (labels && !contains(shared, labels))) throw new Error('The calculation must stay inside the shared cells.');
  if (labels && (labels.cols !== 1 || data.cols !== 1 || labels.startRow !== data.startRow || labels.endRow !== data.endRow)) {
    throw new Error('Group labels and values must each be one column covering the same rows.');
  }

  const total = emptyStats();
  const groups = new Map<Cell, ReturnType<typeof emptyStats>>();
  for (let row = data.startRow; row <= data.endRow; row++) {
    const cells = snapshot.values[row - shared.startRow];
    if (labels) {
      const label = cells[labels.startCol - shared.startCol];
      if (typeof label === 'string' && label.length > 160) throw new Error('Group labels must be at most 160 characters.');
      if (!groups.has(label)) groups.set(label, emptyStats());
      if (groups.size > 50) throw new Error('A grouped calculation supports up to 50 distinct labels.');
      include(groups.get(label)!, cells[data.startCol - shared.startCol]);
    }
    for (let col = data.startCol; col <= data.endCol; col++) include(total, cells[col - shared.startCol]);
  }
  return { range, ...finish(total), ...(labels ? { groupBy, groups: Array.from(groups, ([label, stats]) => ({ label, ...finish(stats) })) } : {}) };
}
