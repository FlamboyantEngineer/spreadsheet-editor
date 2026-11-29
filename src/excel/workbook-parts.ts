import { posix } from 'node:path';
import { zipSync } from 'fflate';
import type { ImportContext } from './import-cell.js';
import type { WorksheetXml } from './worksheet-xml.js';
import { readXlsxXml } from './xlsx-xml.js';

const RELS = 'xl/_rels/workbook.xml.rels';
const BOOK = 'xl/workbook.xml';
const RELATIONSHIP_NAMESPACES = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'http://purl.oclc.org/ooxml/officeDocument/relationships',
]);

type Parts = Record<string, Uint8Array>;
type Relationship = { type: string; target: string };

function relationships(parts: Parts, replacements: Parts) {
  const byId = new Map<string, Relationship>();
  const xml = readXlsxXml(parts[RELS], {
    open(name, attributes, depth) {
      if (depth !== 2 || name !== 'Relationship') return;
      const { Type: type, Target: target } = attributes;
      const sheet = type.endsWith('/worksheet') && attributes.TargetMode !== 'External';
      const path = sheet ? posix.resolve('/xl', target).slice(1) : target;
      byId.set(attributes.Id, { type, target: path });
      // ExcelJS accepts absolute package targets but does not resolve relative dot segments.
      if (sheet && target.includes('./')) return { ...attributes, Target: '/' + path };
    },
  });
  if (xml) replacements[RELS] = xml;
  return byId;
}

/** Relationship namespace bindings in scope at this element, including local redeclarations. */
function bindings(
  parent: ReadonlyMap<string, string>,
  attributes: Readonly<Record<string, string>>,
) {
  const declarations = Object.keys(attributes).filter((key) => key.startsWith('xmlns:'));
  if (!declarations.length) return parent;
  const result = new Map(parent);
  for (const key of declarations) {
    const prefix = key.slice(6);
    if (RELATIONSHIP_NAMESPACES.has(attributes[key])) result.set(prefix, attributes[key]);
    else result.delete(prefix);
  }
  return result;
}

export function workbookParts(
  bytes: Uint8Array,
  { parts, worksheets }: { parts: Parts; worksheets: ReadonlyMap<string, WorksheetXml> },
  warn: ImportContext['warn'],
) {
  const replacements: Parts = {};
  const rels = relationships(parts, replacements);
  const paths = new Map<number, string>();
  const scopes: ReadonlyMap<string, string>[] = [new Map()];
  const xml = readXlsxXml(parts[BOOK], {
    open(name, attributes, depth) {
      if (depth > 3) return;
      const prefixes = bindings(scopes[depth - 1], attributes);
      scopes[depth] = prefixes;
      if (depth !== 3) return;
      if (name === 'definedName')
        warn({
          code: 'defined-name',
          message: 'Excel defined names are omitted. Formulas using them need a host-defined name.',
          location: attributes.name,
        });
      if (name !== 'sheet') return;
      const binding = Array.from(prefixes).find(([prefix]) =>
        Object.hasOwn(attributes, prefix + ':id'),
      );
      if (!binding) return;
      const [prefix, namespace] = binding,
        key = prefix + ':id',
        id = attributes[key];
      const part = rels.get(id);
      if (part?.type.endsWith('/chartsheet'))
        warn({
          code: 'chart-sheet',
          message: 'Chart sheets are omitted.',
          location: attributes.name,
        });
      else if (part?.type.endsWith('/worksheet'))
        paths.set(Number(attributes.sheetId), part.target);
      // ExcelJS reads the literal attribute r:id even when another prefix has the same namespace.
      if (key !== 'r:id') {
        const attrs: Record<string, string> = {
          ...attributes,
          'xmlns:r': namespace,
          'r:id': id,
        };
        delete attrs[key];
        return attrs;
      }
    },
  });
  if (xml) replacements[BOOK] = xml;
  for (const [path, sheet] of worksheets)
    if (sheet.normalized) replacements[path] = sheet.normalized;
  return {
    paths,
    bytes: Object.keys(replacements).length
      ? zipSync({ ...parts, ...replacements }, { level: 0 })
      : bytes,
  };
}
