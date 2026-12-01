import type JSZip from 'jszip';
import { decodeBase64 } from '../../digest/base64';
import { PACKAGE_IMAGE_CONTENT_TYPES } from '../../opc/package-image';
import { decodeXmlBytes } from '../../xml/decode';
import type { ImportedDocument } from './import-document';
import { ODF, attr, child, elements, fontFamily } from './odt-styles';

const LO_EXT = 'urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0';

export class OdfAssets {
	constructor(
		private readonly maxPartBytes: number,
		private readonly zip?: JSZip,
	) {}

	key(node: Element): string | Element {
		const path = localPartPath(attr(node, ODF.xlink, 'href'));
		return path && !child(node, ODF.office, 'binary-data') ? path : node;
	}

	async bytes(node: Element): Promise<Uint8Array | undefined> {
		const inline = child(node, ODF.office, 'binary-data');
		if (inline) {
			const encoded = inline.textContent ?? '';
			// Ignore XML whitespace when counting the decoded length.
			const compact = encoded.replace(/[\t\n\r ]+/g, '');
			const size = Math.floor((compact.replace(/={1,2}$/, '').length * 3) / 4);
			if (size > this.maxPartBytes) return;
			return decodeBase64(compact);
		}
		const path = localPartPath(attr(node, ODF.xlink, 'href'));
		if (path) return this.zip?.file(path)?.async('uint8array');
	}

	async picture(node: Element): Promise<{ data: Uint8Array; extension: string } | undefined> {
		const data = await this.bytes(node);
		if (!data?.length) return;
		const key = this.key(node);
		const extension = typeof key === 'string' ? key.split('.').at(-1)?.toLowerCase() : undefined;
		const type =
			extension && Object.hasOwn(PACKAGE_IMAGE_CONTENT_TYPES, extension)
				? extension
				: inlinePictureType(data);
		if (type) return { data, extension: type };
	}

	async readFonts(documents: readonly Element[], imported: ImportedDocument): Promise<void> {
		const packageFonts = new Map<string, Uint8Array | undefined>();
		for (const root of documents) {
			for (const face of elements(child(root, ODF.office, 'font-face-decls'))) {
				if (face.namespaceURI !== ODF.style || face.localName !== 'font-face') continue;
				const family = fontFamily(face);
				if (!family) continue;
				for (const uri of elements(child(face, ODF.svg, 'font-face-src'))) {
					if (uri.namespaceURI !== ODF.svg || uri.localName !== 'font-face-uri') continue;
					const key = this.key(uri);
					let data: Uint8Array | undefined;
					if (typeof key === 'string') {
						if (!packageFonts.has(key)) packageFonts.set(key, await this.bytes(uri));
						data = packageFonts.get(key);
					} else data = await this.bytes(uri);
					const weight = attr(uri, LO_EXT, 'font-weight');
					const style = attr(uri, LO_EXT, 'font-style');
					if (
						!data ||
						!(await imported.fonts.add(family, data, {
							...(weight && { bold: weight === 'bold' || Number(weight) >= 700 }),
							...(style && { italic: style === 'italic' || style === 'oblique' }),
						}))
					)
						imported.model.warnings.push(
							'Some OpenDocument Text fonts could not be embedded in the converted DOCX.',
						);
				}
			}
		}
	}
}

function localPartPath(href: string | undefined): string | undefined {
	if (!href) return;
	try {
		const path = decodeURIComponent(href).replace(/^\.\//, '');
		if (
			/[\\:?#\x00-\x1f]/.test(path) ||
			path.split('/').some((part) => !part || part === '..' || part === '.')
		)
			return;
		return path;
	} catch {
		return;
	}
}

/** Flat ODF can carry pictures as binary-data with neither a filename nor a MIME type. */
function inlinePictureType(bytes: Uint8Array): string | undefined {
	const start = String.fromCharCode(...bytes.subarray(0, 8));
	if (start === '\x89PNG\r\n\x1a\n') return 'png';
	if (start.startsWith('\xff\xd8\xff')) return 'jpg';
	if (/^GIF8[79]a/.test(start)) return 'gif';
	if (start.startsWith('BM')) return 'bmp';
	if (start.startsWith('II*\x00') || start.startsWith('MM\x00*')) return 'tiff';
	if (start.startsWith('RIFF') && String.fromCharCode(...bytes.subarray(8, 12)) === 'WEBP')
		return 'webp';
	if (
		/^\s*(?:<\?xml[^>]*>\s*)?<svg(?:\s|>)/u.test(
			decodeXmlBytes(bytes.subarray(0, 4096), { fatal: false }),
		)
	)
		return 'svg';
}
