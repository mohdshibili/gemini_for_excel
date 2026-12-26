import { chartData, parseRange, type ChartAction, type Selection } from '../shared/contracts';
import { add, children, parseXml, relationships, XlsxPackage } from './xlsx-package';

const c = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const xdr = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
function xmlText(value: string) { return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;'); }
function linkedData(kind: 'str' | 'num', ref: string, values: (string | number)[]) {
  const points = values.map((v, i) => `<c:pt idx="${i}"><c:v>${xmlText(String(v))}</c:v></c:pt>`).join('');
  return `<c:${kind}Ref><c:f>${xmlText(ref)}</c:f><c:${kind}Cache>${kind === 'num' ? '<c:formatCode>General</c:formatCode>' : ''}<c:ptCount val="${values.length}"/>${points}</c:${kind}Cache></c:${kind}Ref>`;
}

function chartXml(action: ChartAction, snapshot: Selection) {
  const data = chartData(action, snapshot);
  const ref = (range: string) => `'${snapshot.sheetName.replaceAll("'", "''")}'!${range.toUpperCase().replaceAll('$', '').replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`;
  const categories = linkedData('str', ref(action.categories), data.map(r => r.category));
  const series = action.series.map((s, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${xmlText(s.name)}</c:v></c:tx><c:cat>${categories}</c:cat><c:val>${linkedData('num', ref(s.range), data.map(row => row.values[i]))}</c:val></c:ser>`).join('');
  const pie = action.chartType === 'pie', line = action.chartType === 'line', horizontal = action.chartType === 'bar';
  const tag = pie ? 'pieChart' : line ? 'lineChart' : 'barChart';
  const options = pie ? '<c:varyColors val="1"/>' : line ? '<c:grouping val="standard"/>' : `<c:barDir val="${horizontal ? 'bar' : 'col'}"/><c:grouping val="clustered"/>`;
  const axis = (tag: string, id: number, other: number, pos: string) => `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="${pos}"/><c:crossAx val="${other}"/><c:crosses val="autoZero"/></c:${tag}>`;
  const axes = pie ? '' : axis('catAx', 1, 2, horizontal ? 'l' : 'b') + axis('valAx', 2, 1, horizontal ? 'b' : 'l');
  const title = `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xmlText(action.title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`;
  const legend = pie || action.series.length > 1 ? '<c:legend><c:legendPos val="r"/></c:legend>' : '';
  return `<c:chartSpace xmlns:c="${c}" xmlns:a="${a}"><c:chart>${title}<c:plotArea><c:${tag}>${options}${series}${pie ? '' : '<c:axId val="1"/><c:axId val="2"/>'}</c:${tag}>${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

export function appendChart(pkg: XlsxPackage, sheetPath: string, sheet: Element, action: ChartAction, source: Selection, index: number) {
  let drawing = children(sheet, 'drawing')[0];
  let drawingPath: string;
  if (drawing) drawingPath = pkg.related(sheetPath, drawing.getAttributeNS(relationships, 'id')!, 'drawing');
  else {
    drawingPath = pkg.newPart('xl/drawings/drawing', 'drawing', `<xdr:wsDr xmlns:xdr="${xdr}"/>`);
    const later = Array.from(sheet.children).find(el => ['legacyDrawing', 'legacyDrawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'].includes(el.localName));
    drawing = add(sheet, 'drawing'); sheet.insertBefore(drawing, later ?? null);
    drawing.setAttributeNS(relationships, 'r:id', pkg.link(sheetPath, drawingPath, 'drawing'));
  }
  const root = pkg.xml(drawingPath);
  if (root.namespaceURI !== xdr) throw new Error('Unsupported drawing format. Use Create chart instead.');
  const objectIds = Array.from(root.getElementsByTagNameNS(xdr, 'cNvPr'), node => node.getAttribute('id'));
  let id = 1; while (objectIds.includes(String(id))) id++;
  const chartPath = pkg.newPart('xl/charts/chart', 'drawingml.chart', chartXml(action, source));
  const rel = pkg.link(drawingPath, chartPath, 'chart');
  const bounds = parseRange(action.range);
  const anchor = parseXml(`<xdr:oneCellAnchor xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:c="${c}" xmlns:r="${relationships}">
    <xdr:from><xdr:col>${Math.min(bounds.endCol + 2, 16375)}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${Math.min(bounds.startRow + index * 18, 1048556)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="5334000" cy="2857500"/>
    <xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Gemini chart ${id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${c}"><c:chart r:id="${rel}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`);
  root.appendChild(root.ownerDocument.importNode(anchor.documentElement, true));
  pkg.save(drawingPath);
}
