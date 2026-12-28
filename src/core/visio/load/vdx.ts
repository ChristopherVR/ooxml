import { decodeBase64 } from '../../digest/base64';
import { buildContentTypesXml } from '../../opc/content-types';
import { NS, buildXml, decodeXmlBytes, parseXml, xmlEncodingOf } from '../../xml/index';
import { element, relationships, root } from '../create-document';
import { diagnosticCollector } from '../diagnostics';
import { writeEditedPackage } from '../edit-package';
import { VISIO_RASTER_IMAGE_LIMITS } from '../media';
import { operationMemory, withOperationMemory } from '../memory-budget';
import type { VisioDocument } from '../model';
import { DEFAULTS, VisioPackageError, fail, type VisioPackageLimits } from '../package-common';
import { DRAWING_MAIN } from '../package-kind';
import { parseVsdx, type ParseVsdxOptions } from '../parser';
import { VISIO_MAX_SHAPES } from '../scene-limits';
import { inspectXml } from '../xml-validation';
import { contents, header, part, parts, sheet, type PreviewContext } from './vdx-sheet';

function documentPart(source: Element): Element {
	const doc = root('VisioDocument');
	for (const item of parts(source)) {
		switch (item.localName) {
			case 'Colors':
			case 'FaceNames':
			case 'Fonts':
			case 'StyleSheets': {
				const group = element(doc, item.localName === 'Fonts' ? 'FaceNames' : item.localName);
				for (const entry of parts(item)) {
					switch (entry.localName) {
						case 'ColorEntry':
						case 'FaceName':
							header(group, entry);
							break;
						case 'FontEntry':
							header(group, entry, 'FaceName');
							break;
						case 'StyleSheet':
							sheet(header(group, entry), entry);
							break;
					}
				}
				break;
			}
			case 'DocumentSheet':
				sheet(header(doc, item), item);
				break;
			case 'DocumentSettings':
				header(doc, item);
				break;
		}
	}
	return doc;
}

function drawing(bytes: Uint8Array, limits: VisioPackageLimits, check: () => void): Element {
	const memory = operationMemory(limits, bytes.length);
	try {
		const xml = decodeXmlBytes(bytes);
		// The old DOM, the equivalent cells and rows with attributes and the serialized
		// parts coexist until the temporary package has been written.
		const nodes = inspectXml(xml, limits, check, xmlEncodingOf(bytes), memory, 4);
		if (nodes > limits.maxTotalXmlNodes) fail('LIMIT_XML_TOTAL', 'VDX node limit exceeded.');
		const source = parseXml(xml, { label: 'VDX' }).documentElement;
		check();
		if (
			source.localName !== 'VisioDocument' ||
			![
				'http://schemas.microsoft.com/visio/2003/core',
				'http://schemas.microsoft.com/visio/2003/10/core',
			].includes(source.namespaceURI ?? '')
		)
			fail('UNSUPPORTED_FORMAT', 'Expected a Visio XML drawing.');
		return source;
	} catch (error) {
		if (error instanceof VisioPackageError) throw error;
		return fail('INVALID_XML', 'Cannot read the Visio XML drawing.');
	}
}

/** A temporary, internal package lets preview reuse the normal inheritance, layout, image
 * and page readers. It is never returned to a host as a replacement for the original XML. */
async function preview(
	input: Uint8Array,
	options: ParseVsdxOptions,
	limits: VisioPackageLimits,
	deadline: number,
	check: () => void,
) {
	const source = drawing(input, limits, check);
	const pages = part(source, 'Pages');
	if (!pages || !part(pages, 'Page')) fail('INVALID_VDX', 'The VDX file has no drawing pages.');
	const masters = part(source, 'Masters');
	const files = new Map<string, Uint8Array>();
	const overrides = new Map([['/visio/document.xml', DRAWING_MAIN]]);
	const encoder = new TextEncoder();
	let size = 0;
	const put = (path: string, data: Element | string | Uint8Array) => {
		check();
		const bytes =
			data instanceof Uint8Array
				? data
				: encoder.encode(typeof data === 'string' ? data : buildXml(data));
		if (files.size >= limits.maxEntries) fail('LIMIT_ENTRIES', 'VDX part count exceeded.');
		if (bytes.length > limits.maxEntryBytes || (size += bytes.length) > limits.maxTotalBytes)
			fail('LIMIT_ENTRY', 'VDX preview exceeds the configured size limit.');
		files.set(path, bytes);
	};
	put('_rels/.rels', relationships([['document', 'visio/document.xml']]));
	put('visio/document.xml', documentPart(source));
	put(
		'visio/_rels/document.xml.rels',
		relationships([
			['pages', 'pages/pages.xml'],
			...(masters ? [['masters', 'masters/masters.xml'] as const] : []),
		]),
	);
	let images = 0;
	let omitted = false;
	const maxImage = options.images?.maxImageBytes ?? VISIO_RASTER_IMAGE_LIMITS.maxImageBytes;
	let pictures: [string, string][] = [];
	const ctx: PreviewContext = {
		check,
		shapesLeft: options.maxShapes ?? VISIO_MAX_SHAPES,
		maxDepth: options.maxShapeDepth ?? 64,
		picture(parent, data) {
			const kind = data.getAttribute('ForeignType') ?? '';
			const encoded = data.textContent ?? '';
			const bytes =
				['Bitmap', '32'].includes(kind) &&
				encoded.replace(/\s+/g, '').length <= Math.ceil(maxImage / 3) * 4
					? decodeBase64(encoded)
					: undefined;
			if (!bytes?.length || bytes.length > maxImage || bytes.length > limits.maxEntryBytes) {
				omitted = true;
				return;
			}
			const name = `image${++images}.bin`;
			put(`visio/media/${name}`, bytes);
			pictures.push(['image', `../media/${name}`]);
			const foreign = element(parent, 'ForeignData', { ForeignType: 'Bitmap' });
			element(foreign, 'Rel').setAttributeNS(NS.r, 'r:id', `rId${pictures.length}`);
		},
	};
	const group = (items: Element, kind: 'Page' | 'Master') => {
		const type = kind.toLowerCase();
		const folder = `visio/${type}s`;
		const index = root(kind + 's');
		const entries: [string, string][] = [];
		for (const item of parts(items)) {
			if (item.localName !== kind) continue;
			check();
			const name = `${type}${entries.length + 1}.xml`;
			entries.push([type, name]);
			const record = header(index, item);
			const pageSheet = part(item, 'PageSheet');
			if (pageSheet) sheet(header(record, pageSheet), pageSheet);
			element(record, 'Rel').setAttributeNS(NS.r, 'r:id', `rId${entries.length}`);
			const body = root(kind + 'Contents');
			pictures = [];
			contents(body, part(item, kind + 'Contents') ?? item, ctx);
			if (pictures.length) put(`${folder}/_rels/${name}.rels`, relationships(pictures));
			put(`${folder}/${name}`, body);
			overrides.set(`/${folder}/${name}`, `application/vnd.ms-visio.${type}+xml`);
		}
		put(`${folder}/${type}s.xml`, index);
		put(`${folder}/_rels/${type}s.xml.rels`, relationships(entries));
		overrides.set(`/${folder}/${type}s.xml`, `application/vnd.ms-visio.${type}s+xml`);
	};
	if (masters) group(masters, 'Master');
	group(pages, 'Page');
	put(
		'[Content_Types].xml',
		buildContentTypesXml({
			defaults: new Map([
				['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
				['xml', 'application/xml'],
				['bin', 'application/octet-stream'],
			]),
			overrides,
		}),
	);
	const bytes = await writeEditedPackage(files, limits.maxInputBytes, deadline, check);
	return { bytes, omitted, macros: !!part(source, 'VBProjectData') };
}

export async function parseLegacyVdx(
	input: Uint8Array,
	options: ParseVsdxOptions,
): Promise<VisioDocument> {
	const limits = { ...DEFAULTS, ...withOperationMemory(options.limits, input.length, 'open') };
	for (const value of Object.values(limits))
		if (!Number.isFinite(value) || value <= 0)
			fail('INVALID_LIMITS', 'Package limits must be finite positive numbers.');
	if (input.length > limits.maxInputBytes) fail('LIMIT_INPUT', 'VDX input exceeds limit.');
	const deadline = Date.now() + limits.maxRuntimeMs;
	const check = () => {
		if (Date.now() >= deadline) fail('LIMIT_RUNTIME', 'VDX preview deadline exceeded.');
	};
	const memory = operationMemory(limits, input.length);
	const result = await memory.scope(() => preview(input, options, limits, deadline, check));
	check();
	const reader = { ...options, limits: { ...limits, maxRuntimeMs: deadline - Date.now() } };
	delete reader.documentCache;
	const model = await parseVsdx(result.bytes, reader);
	check();
	const diagnostics = diagnosticCollector(options.maxDiagnostics ?? 2_000);
	diagnostics.report(
		'legacy-vdx-preview',
		'Read-only VDX preview uses stored values. Keep the original drawing for editing and embedded content.' +
			(result.macros ? ' The VBA project remains in the original file only.' : ''),
	);
	if (result.omitted)
		diagnostics.report(
			'vdx-foreign-data',
			'Some embedded objects or images could not be previewed.',
		);
	for (const note of model.diagnostics) diagnostics.report(note.code, note.message, note);
	return { ...model, format: 'vdx', diagnostics: diagnostics.finish() };
}
