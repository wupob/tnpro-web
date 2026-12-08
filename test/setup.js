import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
globalThis.DOMParser ??= DOMParser;
globalThis.XMLSerializer ??= XMLSerializer;
