import { SaxesParser } from 'saxes';

type Attributes = Readonly<Record<string, string>>;
/** Returning false omits a subtree; returning attributes rewrites its opening tag for ExcelJS. */
interface XmlEvents {
  open?(name: string, attributes: Attributes, depth: number): void | false | Attributes;
  close?(depth: number): void;
  text?(value: string): void;
}

const decoder = new TextDecoder('utf-8', { fatal: true });

function xmlAttribute(value: string): string {
  return value.replaceAll(/[&<"\t\n\r]/g, (ch) => '&#' + ch.charCodeAt(0) + ';');
}

function openingTag(name: string, attrs: Attributes, empty: boolean) {
  return (
    '<' +
    name +
    Object.entries(attrs)
      .map(([key, value]) => ' ' + key + '="' + xmlAttribute(value) + '"')
      .join('') +
    (empty ? '/>' : '>')
  );
}

/** Reads one bounded OOXML part with matching open and close events, including empty elements. */
export function readXlsxXml(bytes: Uint8Array, events: XmlEvents = {}): Uint8Array | undefined {
  const parser = new SaxesParser({ xmlns: false });
  const source = decoder.decode(bytes);
  const parts: string[] = [];
  let depth = 0,
    omitted = 0,
    copied = 0;
  parser.on('doctype', () => {
    throw new TypeError('XML declarations for document types and entities are unsupported.');
  });
  parser.on('opentag', ({ name, attributes, isSelfClosing }) => {
    if (++depth > 128) throw new RangeError('XLSX XML nesting exceeds its depth limit.');
    const update = events.open?.(name.slice(name.lastIndexOf(':') + 1), attributes, depth);
    if (update === undefined || omitted) return;
    const start = source.lastIndexOf('<', parser.position - 1);
    parts.push(source.slice(copied, start));
    if (update === false) omitted = depth;
    else {
      parts.push(openingTag(name, update, isSelfClosing));
      copied = parser.position;
    }
  });
  parser.on('closetag', () => {
    events.close?.(depth);
    if (omitted === depth) {
      copied = parser.position;
      omitted = 0;
    }
    depth--;
  });
  const onText = (value: string) => events.text?.(value);
  parser.on('text', onText);
  parser.on('cdata', onText);
  parser.write(source).close();
  return parts.length ? new TextEncoder().encode(parts.join('') + source.slice(copied)) : undefined;
}
