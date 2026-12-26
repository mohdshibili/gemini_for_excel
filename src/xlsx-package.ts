import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

export const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const MAX_FILE_BYTES = 12 * 1024 * 1024;

export function parseXml(text: string): XMLDocument {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.doctype || doc.getElementsByTagName('parsererror').length) throw new Error('The workbook contains unsupported XML. Use Apply changes instead.');
  return doc;
}

export function children(node: Element, name: string): Element[] {
  return Array.from(node.children).filter(child => child.localName === name && child.namespaceURI === node.namespaceURI);
}
export function add(parent: Element, name: string, attributes: Record<string, string> = {}): Element {
  const element = parent.ownerDocument.createElementNS(parent.namespaceURI, name);
  for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
  parent.appendChild(element);
  return element;
}
export function relPath(part: string) { return part.replace(/([^/]+)$/, '_rels/$1.rels'); }

export class XlsxPackage {
  private files: ReturnType<typeof unzipSync>;
  private documents = new Map<string, XMLDocument>();
  constructor(bytes: Uint8Array) {
    let expanded = 0, entries = 0;
    if (bytes.length > MAX_FILE_BYTES) throw new Error('Edited copies support files up to 12 MB. Use Apply changes instead.');
    this.files = unzipSync(bytes, { filter: entry => {
      expanded += entry.originalSize;
      if (expanded > 64 * 1024 * 1024 || ++entries > 4000) throw new Error('This workbook is too large to edit as a copy.');
      if (/^_xmlsignatures\//i.test(entry.name)) throw new Error('A signed workbook cannot be edited as a copy without invalidating its signature.');
      return !entry.name.endsWith('/');
    } });
    const types = this.xml('[Content_Types].xml');
    if (!children(types, 'Override').some(node => node.getAttribute('PartName') === '/xl/workbook.xml' && node.getAttribute('ContentType') === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml')) throw new Error('Open edited copy supports standard .xlsx workbooks only.');
  }
  has(path: string) { return Object.hasOwn(this.files, path) || this.documents.has(path); }
  xml(path: string, initial?: string): Element {
    let doc = this.documents.get(path);
    if (!doc) {
      if (!this.has(path) && !initial) throw new Error(`The workbook is missing ${path}. Use Apply changes instead.`);
      doc = parseXml(this.has(path) ? strFromU8(this.files[path]) : initial!);
      this.documents.set(path, doc);
    }
    return doc.documentElement;
  }
  related(part: string, id: string, kind: string): string {
    const rel = children(this.xml(relPath(part)), 'Relationship').find(node => node.getAttribute('Id') === id && node.getAttribute('Type') === `${relationships}/${kind}`);
    if (!rel || rel.getAttribute('TargetMode') === 'External') throw new Error(`The workbook has an unsupported ${kind} relationship.`);
    const url = new URL(rel.getAttribute('Target')!, `https://xlsx.invalid/${part}`);
    if (url.origin !== 'https://xlsx.invalid') throw new Error('External workbook parts are unsupported.');
    return decodeURIComponent(url.pathname.slice(1));
  }
  link(part: string, target: string, kind: string) {
    const path = relPath(part);
    const rels = this.xml(path, `<Relationships xmlns="${packageRels}"/>`);
    const ids = new Set(children(rels, 'Relationship').map(node => node.getAttribute('Id')));
    let index = 1; while (ids.has(`rId${index}`)) index++;
    const id = `rId${index}`;
    add(rels, 'Relationship', { Id: id, Type: `${relationships}/${kind}`, Target: `/${target}` });
    this.save(path);
    return id;
  }
  newPart(pathPrefix: string, contentType: string, xml: string) {
    let i = 1; while (this.has(`${pathPrefix}${i}.xml`)) i++;
    const path = `${pathPrefix}${i}.xml`;
    this.xml(path, xml); this.save(path);
    add(this.xml('[Content_Types].xml'), 'Override', { PartName: `/${path}`, ContentType: `application/vnd.openxmlformats-officedocument.${contentType}+xml` });
    this.save('[Content_Types].xml');
    return path;
  }
  removeCalcChain(book: string) {
    const rel = children(this.xml(relPath(book)), 'Relationship').find(node => node.getAttribute('Type') === `${relationships}/calcChain`);
    if (!rel) return;
    const path = this.related(book, rel.getAttribute('Id')!, 'calcChain');
    rel.remove(); this.save(relPath(book));
    const types = this.xml('[Content_Types].xml');
    children(types, 'Override').find(node => node.getAttribute('PartName') === `/${path}`)?.remove();
    this.save('[Content_Types].xml'); this.documents.delete(path); delete this.files[path];
  }
  save(path: string) { this.files[path] = strToU8(new XMLSerializer().serializeToString(this.xml(path).ownerDocument)); }
  bytes() { return zipSync(this.files, { level: 1 }); }
}
