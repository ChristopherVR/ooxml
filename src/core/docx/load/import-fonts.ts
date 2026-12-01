import { generateFontGuid, obfuscateFont } from '../../opc/font-obfuscation';
import { RELATIONSHIP_TYPES } from '../../opc/relationship-types';
import {
	buildRelationshipsXml,
	relationshipsPartFor,
	type RelationshipInput,
} from '../../opc/relationships';
import { openZip } from '../../opc/zip-limits';
import {
	embeddingPermission,
	mayEmbedFontInEditableDocument,
	readSfntFsType,
} from '../../text/truetype/embedding';
import { NS } from '../../xml/namespaces';
import { buildXml, makeW, parseXml } from '../xml';
import { ensureContentTypeOverride, ensureDocumentRelationship } from '../zip-parts';

interface ImportedFace {
	data: Uint8Array;
	subset: boolean;
}

const FONT_SLOTS = ['embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic'] as const;
const FONT_TABLE = 'word/fontTable.xml';

const permitsEmbedding = (flags: number) =>
	mayEmbedFontInEditableDocument(embeddingPermission(flags));

/** Validate the standalone sfnt table directory and classify its default face by OS/2/head. */
function sfntStyle(bytes: Uint8Array): { bold: boolean; italic: boolean } | undefined {
	if (bytes.length < 32) return;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const version = view.getUint32(0);
	if (version !== 0x00010000 && version !== 0x4f54544f && version !== 0x74727565) return;
	const count = view.getUint16(4);
	if (count === 0 || 12 + count * 16 > bytes.length) return;
	let headStyle = 0;
	let selection: number | undefined;
	let weight = 0;
	for (let record = 12; record < 12 + count * 16; record += 16) {
		const tag = view.getUint32(record);
		const offset = view.getUint32(record + 8);
		const length = view.getUint32(record + 12);
		if (offset > bytes.length || length > bytes.length - offset) return;
		if (tag === 0x68656164 && length >= 46) headStyle = view.getUint16(offset + 44);
		if (tag === 0x4f532f32 && length >= 64) {
			weight = view.getUint16(offset + 4);
			selection = view.getUint16(offset + 62);
		}
	}
	return {
		bold: !!(headStyle & 1) || !!((selection ?? 0) & 32) || weight >= 700,
		italic: !!(headStyle & 2) || !!((selection ?? 0) & 0x201),
	};
}

/** Carries editable source fonts into the normal DOCX package and hence the existing font reader. */
export class ImportedFonts {
	private readonly families = new Map<string, { name: string; faces: Map<number, ImportedFace> }>();
	private used = 0;

	constructor(
		private readonly maxFaceBytes: number,
		private readonly maxTotalBytes: number,
	) {}

	async add(
		family: string,
		bytes: Uint8Array,
		style: { bold?: boolean; italic?: boolean } = {},
	): Promise<boolean> {
		const name = family.trim();
		const available = Math.min(this.maxFaceBytes, this.maxTotalBytes - this.used);
		if (!name || name.length > 255 || /[\x00-\x1f]/.test(name) || bytes.length > this.maxFaceBytes)
			return false;
		let data = bytes;
		let subset = false;
		let fromEot: ReturnType<typeof sfntStyle>;
		let detected = sfntStyle(data);
		if (!detected && bytes[34] === 0x4c && bytes[35] === 0x50) {
			if (available <= 0) return false;
			try {
				const { parseEotMetadata, eotToTtf } = await import('mtx-decompressor');
				const meta = parseEotMetadata(bytes);
				if (meta.rootString || !permitsEmbedding(meta.permissions)) return false;
				data = eotToTtf(bytes, { maxOutputBytes: available });
				detected = sfntStyle(data);
				subset = meta.subset;
				fromEot = { bold: meta.weight >= 700, italic: meta.italic };
			} catch {
				return false;
			}
		}
		if (!detected || !permitsEmbedding(readSfntFsType(data) ?? 0)) return false;
		const bold = style.bold ?? fromEot?.bold ?? detected.bold;
		const italic = style.italic ?? fromEot?.italic ?? detected.italic;
		const slot = Number(bold) + 2 * Number(italic);
		const key = name.toLowerCase();
		let entry = this.families.get(key);
		if (entry?.faces.has(slot)) return true;
		if (data.length > available) return false;
		if (!entry) {
			entry = { name, faces: new Map() };
			this.families.set(key, entry);
		}
		this.used += data.length;
		entry.faces.set(slot, { data, subset });
		return true;
	}

	async write(bytes: Uint8Array): Promise<Uint8Array> {
		if (!this.families.size) return bytes;
		const zip = await openZip(bytes, { label: 'Converted DOCX' });
		const xml = parseXml(`<w:fonts xmlns:w="${NS.w}" xmlns:r="${NS.r}"/>`);
		const relationships = new Map<string, RelationshipInput>();
		for (const { name, faces } of this.families.values()) {
			const font = makeW(xml, 'font');
			font.setAttributeNS(NS.w, 'w:name', name);
			xml.documentElement.appendChild(font);
			for (const [slot, face] of [...faces].sort(([a], [b]) => a - b)) {
				const id = `rId${relationships.size + 1}`;
				const key = generateFontGuid();
				const target = `fonts/${key}.odttf`;
				relationships.set(id, { type: RELATIONSHIP_TYPES.font, target, mode: 'Internal' });
				zip.file(`word/${target}`, obfuscateFont(face.data, key), { createFolders: false });
				const embed = makeW(xml, FONT_SLOTS[slot]!);
				embed.setAttributeNS(NS.r, 'r:id', id);
				embed.setAttributeNS(NS.w, 'w:fontKey', `{${key}}`);
				if (face.subset) embed.setAttributeNS(NS.w, 'w:subsetted', '1');
				font.appendChild(embed);
			}
		}
		zip.file(FONT_TABLE, buildXml(xml), { createFolders: false });
		zip.file(relationshipsPartFor(FONT_TABLE), buildRelationshipsXml(relationships), {
			createFolders: false,
		});
		const types = parseXml(await zip.file('[Content_Types].xml')!.async('string'));
		const extension = types.createElementNS(NS.contentTypes, 'Default');
		extension.setAttribute('Extension', 'odttf');
		extension.setAttribute(
			'ContentType',
			'application/vnd.openxmlformats-officedocument.obfuscatedFont',
		);
		types.documentElement.insertBefore(extension, types.documentElement.firstChild);
		zip.file('[Content_Types].xml', buildXml(types));
		await ensureContentTypeOverride(
			zip,
			FONT_TABLE,
			'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml',
		);
		await ensureDocumentRelationship(zip, RELATIONSHIP_TYPES.fontTable, 'fontTable.xml');
		return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
	}
}
