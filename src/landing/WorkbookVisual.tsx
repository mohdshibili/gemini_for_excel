import { ChartNoAxesColumnIncreasing, FileSpreadsheet, Table2 } from 'lucide-react';
import { sampleData } from '../../shared/sample-data';

const sales = sampleData.slice(1).map(([month, region, , units, price, revenue]) => ({
  month: String(month), region: String(region), units: Number(units), price: Number(price), revenue: Number(revenue),
}));
const months = [...new Set(sales.map(row => row.month))];
export const regions = [...new Set(sales.map(row => row.region))].map(name => ({
  name, total: sales.filter(row => row.region === name).reduce((sum, row) => sum + row.revenue, 0),
}));
const totalRevenue = regions.reduce((sum, region) => sum + region.total, 0);
const largestSale = Math.max(...sales.map(row => row.revenue));
export const formatNumber = (value: number) => value.toLocaleString('en-US');

export function SalesChart() {
  return <div className="sales-chart" role="img" aria-label={`Revenue for eight sales rows, in worksheet order: ${sales.map(row => `${row.month} ${row.region} ${formatNumber(row.revenue)}`).join('; ')}.`}>
    {months.map(month => <div className="chart-month" key={month}>
      <div className="chart-pair">{sales.filter(row => row.month === month).map(row => <i key={row.region} style={{ height: `${row.revenue / largestSale * 94}%` }} />)}</div>
      <span>{month.slice(0, 3)}</span>
    </div>)}
  </div>;
}

export function WorkbookVisual() {
  return <figure className="workbook-visual hero__art" aria-label="Sample workbook and revenue chart, January to April">
    <div className="plate-label"><span className="plate-cross">+</span> Workbook preview</div>
    <div className="sheet-print">
      <div className="print-title"><FileSpreadsheet size={17} /><strong>Monthly sales</strong><span>.xlsx</span></div>
      <div className="print-formula"><span>F2</span><i>ƒx</i>1,890</div>
      <table aria-label="Excerpt from the Sales worksheet"><thead><tr><th></th>{['A','B','D','F'].map(col => <th key={col}>{col}</th>)}</tr></thead>
        <tbody><tr><th>1</th>{['Month','Region','Units','Revenue'].map(name => <td key={name}>{name}</td>)}</tr>
          {sales.map((row, i) => <tr key={`${row.month}-${row.region}`}><th>{i + 2}</th><td>{row.month}</td><td>{row.region}</td><td>{row.units}</td><td className={i === 0 ? 'selected-value' : ''}>{formatNumber(row.revenue)}</td></tr>)}
        </tbody>
      </table>
      <div className="print-tab"><Table2 size={13} /> Sales</div>
    </div>
    <div className="chart-print">
      <div className="chart-print-heading"><span><ChartNoAxesColumnIncreasing size={16} /> Sales overview</span><span className="chart-period">Jan–Apr</span></div>
      <div className="chart-number">{formatNumber(totalRevenue)}</div><div className="chart-caption">Total revenue</div>
      <SalesChart /><div className="chart-legend"><span>North</span><span>South</span></div>
    </div>
    <figcaption><span>Fig. 01</span><span>Sales!A1:F9</span></figcaption>
  </figure>;
}
