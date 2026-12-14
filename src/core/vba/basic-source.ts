import type JSZip from 'jszip';
import { declaredEntrySize, openZip, type ZipLimits } from '../opc/zip-limits';
import { decodeXmlBytes, parseXml } from '../xml/index';
import { DEFAULT_VBA_MODEL_LIMITS } from './limits';

export type BasicDocumentKind = 'spreadsheet' | 'text' | 'presentation';
const SCRIPT = 'http://openoffice.org/2000/script';
const IDENTIFIER = /^\p{L}[\p{L}\p{Nd}_]{0,254}$/u;

// Only this fixed marker in the prolog is part of the export format. Never
// load module.dtd. All other DTDs and entities are refused by the XML reader.
const FORMAT_MARKER =
	/^(\s*(?:<\?xml\s[^?]*\?>\s*)?)<!DOCTYPE script:module PUBLIC "-\/\/OpenOffice\.org\/\/DTD OfficeDocument 1\.0\/\/EN" "module\.dtd">/;

/** Read a single user-selected source module. This does not decide trust,
 * follow event bindings, run code or import the document contents. */
export async function readOpenDocumentBasicModule(
	input: Uint8Array | ArrayBuffer,
	kind: BasicDocumentKind,
	name: string,
	library = 'Standard',
	limits: ZipLimits = {},
): Promise<string> {
	if (!['text', 'spreadsheet', 'presentation'].includes(kind))
		throw new Error('Unknown document kind.');
	const zip = await openZip(input, { ...limits, label: 'OpenDocument', caseSensitiveNames: true });
	const mime = zip.file('mimetype');
	const type = mime && declaredEntrySize(mime) <= 128 ? (await mime.async('string')).trim() : '';
	const expected = 'application/vnd.oasis.opendocument.' + kind;
	if (type !== expected && type !== expected + '-template')
		throw new Error('Unexpected OpenDocument media type.');
	return readBasicPart(zip, name, library, 1024);
}

export async function readBasicPart(zip: JSZip, name: string, library: string, maxNodes: number) {
	if (!IDENTIFIER.test(name) || !IDENTIFIER.test(library))
		throw new Error('Invalid Basic module or library name.');
	const entry = zip.file('Basic/' + library + '/' + name + '.xml');
	if (!zip.file('content.xml') || !entry) throw new Error('Missing document or Basic module.');
	if (declaredEntrySize(entry) > DEFAULT_VBA_MODEL_LIMITS.maxStreamBytes)
		throw new Error('Basic module exceeds its size limit.');
	const xml = decodeXmlBytes(await entry.async('uint8array'));
	const root = parseXml(xml.replace(FORMAT_MARKER, '$1'), {
		label: 'Basic module',
		limits: { maxNodes: Math.min(1024, maxNodes) },
	}).documentElement;
	if (
		!root ||
		root.namespaceURI !== SCRIPT ||
		root.localName !== 'module' ||
		root.getAttributeNS(SCRIPT, 'name') !== name ||
		root.getAttributeNS(SCRIPT, 'language') !== 'StarBasic' ||
		(root.hasAttributeNS(SCRIPT, 'moduleType') &&
			root.getAttributeNS(SCRIPT, 'moduleType') !== 'normal')
	)
		throw new Error('Expected a standard Basic module with the requested name.');
	for (let i = 0; i < root.childNodes.length; i++) {
		const node = root.childNodes[i]!;
		if (node.nodeType !== 3 && node.nodeType !== 4)
			throw new Error('Expected plain Basic module text.');
	}
	const text = root.textContent ?? '';
	if (text.length > DEFAULT_VBA_MODEL_LIMITS.maxModuleChars)
		throw new Error('Basic module exceeds its source limit.');
	return text;
}
