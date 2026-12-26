import { Bar, BarChart, CartesianGrid, Cell, Legend, Line, LineChart, Pie, PieChart, ReferenceLine, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import { chartData, parseRange, type ChartAction, type Selection } from '../shared/contracts';

const colors = Array.from({ length: 6 }, (_, index) => `var(--chart-${index + 1})`);
const tooltipStyle = { backgroundColor: 'var(--surface-raised)', border: '1px solid var(--line-strong)', borderRadius: 8, color: 'var(--ink)', fontSize: 12 };
const number = (value: number) => value.toLocaleString('en-US', { maximumFractionDigits: 2 });
const tick = (value: number) => new Intl.NumberFormat('en-US', { notation: 'compact', maximumFractionDigits: 1 }).format(value);

export default function ChartPreview({ action, snapshot }: { action: ChartAction; snapshot: Selection }) {
  const rows = chartData(action, snapshot);
  const data = rows.map((row) => ({ category: row.category, ...Object.fromEntries(row.values.map((value, index) => [`series${index}`, value])) }));
  const horizontal = action.chartType === 'bar';
  const axes = <>
    <CartesianGrid strokeDasharray="3 3" vertical={horizontal} horizontal={!horizontal} stroke="var(--line)" />
    <XAxis type={horizontal ? 'number' : 'category'} dataKey={horizontal ? undefined : 'category'} tickFormatter={horizontal ? tick : undefined} tick={{ fontSize: 10, fill: 'var(--muted)' }} tickLine={false} axisLine={false} />
    <YAxis type={horizontal ? 'category' : 'number'} dataKey={horizontal ? 'category' : undefined} tickFormatter={horizontal ? undefined : tick} width={horizontal ? 66 : 42} tick={{ fontSize: 10, fill: 'var(--muted)' }} tickLine={false} axisLine={false} />
    <Tooltip formatter={(value) => typeof value === 'number' ? number(value) : String(value)} contentStyle={tooltipStyle} labelStyle={{ color: 'var(--ink)' }} cursor={{ fill: 'var(--surface-hover)' }} />
    {action.series.length > 1 && <Legend wrapperStyle={{ fontSize: 11 }} />}
    {horizontal ? <ReferenceLine x={0} stroke="var(--muted)" /> : <ReferenceLine y={0} stroke="var(--muted)" />}
  </>;
  return <figure className="chart-preview">
    <figcaption>{action.title}</figcaption>
    <div className="chart-canvas" role="group" aria-label={`${action.chartType} chart: ${action.title}. Exact values are in View chart data below.`}>
      <ResponsiveContainer width="100%" height="100%" minWidth={0}>
        {action.chartType === 'pie' ? <PieChart accessibilityLayer>
          <Pie data={data} dataKey="series0" nameKey="category" outerRadius="80%" stroke="var(--surface)" isAnimationActive={false}>{rows.map((_, index) => <Cell key={index} fill={colors[index % colors.length]} />)}</Pie>
          <Tooltip formatter={(value) => typeof value === 'number' ? number(value) : String(value)} contentStyle={tooltipStyle} itemStyle={{ color: 'var(--ink)' }} />
        </PieChart> : action.chartType === 'line' ? <LineChart data={data} accessibilityLayer margin={{ top: 12, right: 10, bottom: 6, left: 0 }}>
          {axes}{action.series.map((series, index) => <Line key={index} name={series.name} dataKey={`series${index}`} type="linear" stroke={colors[index]} strokeWidth={2} strokeDasharray={index ? `${index * 3} 3` : undefined} dot={rows.length < 30} isAnimationActive={false} />)}
        </LineChart> : <BarChart data={data} layout={horizontal ? 'vertical' : 'horizontal'} accessibilityLayer margin={{ top: 12, right: 10, bottom: 6, left: 0 }}>
          {axes}{action.series.map((series, index) => <Bar key={index} name={series.name} dataKey={`series${index}`} fill={colors[index]} maxBarSize={36} isAnimationActive={false} />)}
        </BarChart>}
      </ResponsiveContainer>
    </div>
    <p className="chart-source">{action.chartType} chart · {snapshot.sheetName}!{action.range}<br />{action.series.map((series) => `${series.name}: ${series.range}`).join(' · ')}</p>
    <details className="chart-data"><summary>View chart data · {rows.length} rows</summary><div className="proposal-table-scroll"><table className="proposal-table"><caption className="sr-only">Exact values for {action.title}</caption><thead><tr><th scope="col">Row</th><th scope="col">Category</th>{action.series.map((series, index) => <th scope="col" key={index}>{series.name}</th>)}</tr></thead><tbody>{rows.map((row, index) => <tr key={index}><th scope="row">{parseRange(action.categories).startRow + index + 1}</th><td>{row.category}</td>{row.values.map((value, col) => <td key={col}>{number(value)}</td>)}</tr>)}</tbody></table></div></details>
  </figure>;
}
