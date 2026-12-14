import type JSZip from 'jszip';
import { declaredEntrySize } from '../../opc/zip-limits';
import { BASIC_IDENTIFIER, BASIC_SCRIPT_NS, readBasicPart } from '../../vba/basic-source';
import { DEFAULT_VBA_MODEL_LIMITS as limits } from '../../vba/limits';
import { decodeXmlBytesStrict } from '../../xml/decode-strict';
import { hasNonXml, parseXml } from '../../xml/index';
import { attr, esc, is, kids, NS } from './odf';
import { openOdsPackage } from './read';
import type { SaveOdsOptions } from './write';

type Selection = NonNullable<SaveOdsOptions['basicModules']>;
const LIBRARY = 'http://openoffice.org/2000/library';
const XML = '<?xml version="1.0" encoding="UTF-8"?>\n';
const MANIFEST = 'META-INF/manifest.xml';
const CATALOG = 'Basic/script-lc.xml';
const SIGNATURE = /^META-INF\/[^/]*signatures\.xml$/i;

// Only LibreOffice's two exact prolog markers. Never fetch or emit DTDs.
const CATALOG_MARKER =
	/^(\s*(?:<\?xml\s[^?]*\?>\s*)?)<!DOCTYPE library:libraries PUBLIC "-\/\/OpenOffice\.org\/\/DTD OfficeDocument 1\.0\/\/EN" "libraries\.dtd">/;
const LIBRARY_MARKER =
	/^(\s*(?:<\?xml\s[^?]*\?>\s*)?)<!DOCTYPE library:library PUBLIC "-\/\/OpenOffice\.org\/\/DTD OfficeDocument 1\.0\/\/EN" "library\.dtd">/;

function groupModules(modules: Selection['modules']) {
	if (!Array.isArray(modules) || !modules.length || modules.length > limits.maxModules)
		throw new Error('Expected a non-empty, bounded list of Basic modules.');
	const groups = new Map<string, string[]>();
	const names = new Set<string>();
	const libraries = new Set<string>();
	for (const { name, library = 'Standard' } of modules) {
		if (
			typeof name !== 'string' ||
			typeof library !== 'string' ||
			!BASIC_IDENTIFIER.test(name) ||
			!BASIC_IDENTIFIER.test(library)
		)
			throw new Error('Invalid Basic module or library name.');
		const key = library.toLowerCase();
		if (!groups.has(library)) {
			if (libraries.has(key)) throw new Error('Ambiguous Basic library name.');
			libraries.add(key);
			groups.set(library, []);
		}
		const id = key + '/' + name.toLowerCase();
		if (names.has(id)) throw new Error('Duplicate Basic module selection.');
		names.add(id);
		groups.get(library)!.push(name);
	}
	return groups;
}

function metadataReader(zip: JSZip) {
	let bytes = 0;
	const declared = new Set<string>();
	const account = (path: string) => {
		const part = zip.file(path);
		if (!part || (path !== MANIFEST && !declared.has(path)))
			throw new Error('Missing or undeclared Basic package part: ' + path);
		const size = declaredEntrySize(part);
		bytes += size;
		if (size > limits.maxStreamBytes || bytes > limits.maxTotalBytes)
			throw new Error('Basic package parts exceed their size limit.');
		return part;
	};
	const read = async (path: string, local: 'manifest' | 'libraries' | 'library') => {
		let xml = decodeXmlBytesStrict(await account(path).async('uint8array'));
		if (local !== 'manifest')
			xml = xml.replace(local === 'library' ? LIBRARY_MARKER : CATALOG_MARKER, '$1');
		const root = parseXml(xml, {
			label: 'Basic package metadata',
			limits: { maxNodes: limits.maxEntries * 4 },
			warningsAsErrors: true,
		}).documentElement;
		if (!root || !is(root, local === 'manifest' ? NS.manifest : LIBRARY, local))
			throw new Error('Unexpected Basic package metadata.');
		return root;
	};
	return { read, account, declared };
}

/** Accept only a local library declared in the catalog and its own module list. */
function index(parent: Element, local: 'library' | 'element') {
	const items = new Map<string, Element>();
	const keys = new Set<string>();
	for (const element of kids(parent)) {
		const name = attr(element, LIBRARY, 'name');
		if (
			!is(element, LIBRARY, local) ||
			!name ||
			keys.has(name.toLowerCase()) ||
			kids(element).length
		)
			throw new Error('Unexpected or ambiguous Basic library metadata.');
		keys.add(name.toLowerCase());
		items.set(name, element);
	}
	return items;
}

async function inspect(zip: JSZip, type: string) {
	if (Object.keys(zip.files).some((path) => SIGNATURE.test(path)))
		throw new Error('Cannot copy Basic modules from a signed spreadsheet.');
	const metadata = metadataReader(zip);
	const manifest = await metadata.read(MANIFEST, 'manifest');
	let spreadsheet = false;
	for (const entry of kids(manifest)) {
		const path = attr(entry, NS.manifest, 'full-path');
		if (
			!is(entry, NS.manifest, 'file-entry') ||
			!path ||
			kids(entry).length ||
			SIGNATURE.test(path)
		)
			throw new Error('Unsupported, encrypted or signed spreadsheet manifest.');
		const media = attr(entry, NS.manifest, 'media-type');
		if (path === '/') spreadsheet = media === type;
		if (!path.startsWith('Basic/') || path.endsWith('/')) continue;
		if (media !== 'text/xml' || metadata.declared.has(path))
			throw new Error('Unsupported or duplicate Basic package entry.');
		metadata.declared.add(path);
	}
	if (!spreadsheet) throw new Error('Expected a spreadsheet manifest.');
	const catalog = index(await metadata.read(CATALOG, 'libraries'), 'library');
	return { ...metadata, catalog };
}

/** Rebuild only local library records and escaped text. Never transplant package XML. */
export async function writeBasicModules(
	output: JSZip,
	date: Date,
	selection: Selection,
): Promise<string> {
	const groups = groupModules(selection.modules);
	const { zip, type } = await openOdsPackage(selection.source, {});
	const metadata = await inspect(zip, type);
	const files: string[] = [];
	const encoder = new TextEncoder();
	let bytes = 0;
	let chars = 0;
	const write = (path: string, xml: string) => {
		const data = encoder.encode(XML + xml);
		bytes += data.length;
		if (data.length > limits.maxStreamBytes || bytes > limits.maxTotalBytes)
			throw new Error('Saved Basic package parts exceed their size limit.');
		output.file(path, data, { date, createFolders: false });
		files.push(
			'<manifest:file-entry manifest:full-path="' + path + '" manifest:media-type="text/xml"/>',
		);
	};
	const catalog: string[] = [];
	for (const [library, names] of groups) {
		const descriptor = metadata.catalog.get(library);
		if (
			!descriptor ||
			attr(descriptor, LIBRARY, 'link') !== 'false' ||
			descriptor.hasAttributeNS(NS.xlink, 'href')
		)
			throw new Error('Expected a local Basic library.');
		const folder = 'Basic/' + library + '/';
		const list = folder + 'script-lb.xml';
		const root = await metadata.read(list, 'library');
		if (
			attr(root, LIBRARY, 'name') !== library ||
			attr(root, LIBRARY, 'passwordprotected') !== 'false' ||
			attr(root, LIBRARY, 'readonly') !== 'false' ||
			root.hasAttributeNS(NS.xlink, 'href')
		)
			throw new Error('Unsupported or protected Basic library.');
		const modules = index(root, 'element');
		const items: string[] = [];
		for (const name of names) {
			const item = modules.get(name);
			if (!item || item.hasAttributeNS(NS.xlink, 'href'))
				throw new Error('Expected a listed, local Basic module.');
			const path = folder + name + '.xml';
			metadata.account(path);
			const text = await readBasicPart(zip, name, library, 1024);
			chars += text.length;
			if (chars > limits.maxTotalChars || hasNonXml(text))
				throw new Error('Invalid or oversized Basic source.');
			const escaped = esc(text).replaceAll('\r', '&#13;');
			write(
				path,
				'<script:module xmlns:script="' +
					BASIC_SCRIPT_NS +
					'" script:name="' +
					name +
					'" script:language="StarBasic">' +
					escaped +
					'</script:module>',
			);
			items.push('<library:element library:name="' + name + '"/>');
		}
		write(
			list,
			'<library:library xmlns:library="' +
				LIBRARY +
				'" library:name="' +
				library +
				'" library:readonly="false" library:passwordprotected="false">' +
				items.join('') +
				'</library:library>',
		);
		catalog.push('<library:library library:name="' + library + '" library:link="false"/>');
	}
	write(
		CATALOG,
		'<library:libraries xmlns:library="' +
			LIBRARY +
			'">' +
			catalog.join('') +
			'</library:libraries>',
	);
	return files.join('');
}
