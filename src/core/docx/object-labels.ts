// Names what the placeholder of an embedded object or ActiveX control without a picture stands
// for, from the file's own data: the kind of file, or the kind of control with the caption or value
// it was saved with. Nothing is run and nothing binary is read. Loaded for a document with one.
import type JSZip from 'jszip';
import type { Relationship } from '../opc/index';
import { declaredEntrySize } from '../opc/zip-limits';
import type { InlineImage } from './inline-model';
import type { Block } from './model';
import { resolveInternalTarget } from './package-parts';
import { forEachParagraph } from './parse-warnings';
import { parseReadOnly } from './xml';

const ACTIVEX_NS = 'http://schemas.microsoft.com/office/2006/activeX';
/** The Microsoft Forms controls by class id ([MS-OFORMS] 1.9 and the public Forms reference). */
const CONTROLS: Readonly<Record<string, string>> = {
	'8BD21D10-EC42-11CE-9E0D-00AA006002F3': 'Text box',
	'8BD21D20-EC42-11CE-9E0D-00AA006002F3': 'List box',
	'8BD21D30-EC42-11CE-9E0D-00AA006002F3': 'Combo box',
	'8BD21D40-EC42-11CE-9E0D-00AA006002F3': 'Check box',
	'8BD21D50-EC42-11CE-9E0D-00AA006002F3': 'Option button',
	'8BD21D60-EC42-11CE-9E0D-00AA006002F3': 'Toggle button',
	'D7053240-CE69-11CD-A777-00DD01143C57': 'Command button',
	'978C9E23-D4B0-11CE-BF2D-00AA003F40D0': 'Label',
	'4C599241-6926-101B-9992-00000B65C6F9': 'Image control',
	'79176FB0-B7F2-11CE-97EF-00AA006D2776': 'Spin button',
	'DFD181E0-5E2F-11CE-A449-00AA004A803D': 'Scroll bar',
};
const FILES: readonly [RegExp, string][] = [
	[/\.xl(?:s|sx|sm|sb)$/i, 'Embedded Excel workbook'],
	[/\.do(?:c|cx|cm)$/i, 'Embedded Word document'],
	[/\.(?:ppt|pptx|pptm|sldx|sldm)$/i, 'Embedded PowerPoint presentation'],
	[/\.vsd[xm]?$/i, 'Embedded Visio drawing'],
	[/\.pdf$/i, 'Embedded PDF document'],
];
const MAX_CONTROL_BYTES = 256 * 1024;
const MAX_OBJECTS = 1_000;
const MAX_CAPTION = 80;

/** `Command button: Send`, from the property bag of an `ax:ocx` part. */
function controlLabel(xml: string): string {
	const root = parseReadOnly(xml).documentElement;
	const id = root?.getAttributeNS(ACTIVEX_NS, 'classid') ?? '';
	const kind = CONTROLS[id.replace(/[{}\s]/g, '').toUpperCase()] ?? 'ActiveX control';
	const properties = new Map(
		(root ? Array.from(root.childNodes) : []).flatMap((node) => {
			if (node.nodeType !== 1) return [];
			const element = node as NonNullable<typeof root>;
			if (element.localName !== 'ocxPr' || element.namespaceURI !== ACTIVEX_NS) return [];
			const name = element.getAttributeNS(ACTIVEX_NS, 'name')?.toLowerCase();
			return name ? [[name, element.getAttributeNS(ACTIVEX_NS, 'value') ?? ''] as const] : [];
		}),
	);
	// A box that hides what is typed shows none of it here either.
	const shown = properties.get('passwordchar')
		? undefined
		: (properties.get('caption') ?? properties.get('text'));
	const caption = (shown ?? '').replace(/[\p{Cc}\p{Cf}\s]+/gu, ' ').trim();
	const short = [...caption].slice(0, MAX_CAPTION).join('');
	return caption ? `${kind}: ${short}${short === caption ? '' : '\u2026'}` : kind;
}

async function readControl(zip: JSZip, partName: string): Promise<string> {
	const file = zip.file(partName);
	if (file && declaredEntrySize(file) <= MAX_CONTROL_BYTES)
		try {
			return controlLabel(await file.async('string'));
		} catch {
			// A damaged control part leaves the name of the kind.
		}
	return 'ActiveX control';
}

/** Sets the placeholder text (`unsupported`) of the objects of the main document. */
export async function labelObjects(
	blocks: Block[],
	rels: ReadonlyMap<string, Relationship>,
	zip: JSZip,
): Promise<void> {
	const objects: InlineImage[] = [];
	forEachParagraph(blocks, (paragraph) => {
		for (const { image } of paragraph.runs)
			if (image?.unsupported === 'Embedded object' && objects.length < MAX_OBJECTS)
				objects.push(image);
	});
	/** What each control part says: several objects can name the same one. */
	const labels = new Map<string, string>();
	for (const image of objects) {
		const rel = rels.get(image.relId);
		if (!rel || rel.mode === 'External') continue;
		const partName = resolveInternalTarget(rel.target);
		if (!/\/control$/.test(rel.type)) {
			const kind = FILES.find(([pattern]) => pattern.test(partName))?.[1];
			if (kind) image.unsupported = kind;
			continue;
		}
		let label = labels.get(partName);
		if (label === undefined) {
			label = await readControl(zip, partName);
			labels.set(partName, label);
		}
		image.unsupported = label;
	}
}
