/** Insert > Pictures, Icons and Object, loaded with the first file that is inserted. */
import {
	inspectVisioPicture,
	VISIO_PICTURE_MAX_BYTES,
	type VisioEdit,
	type VisioPage,
} from 'ooxml-core/visio';
import {
	visioDocumentObjectInsertCommand,
	VISIO_DOCUMENT_OBJECT_MAX_BYTES,
	visioIconInsertCommands,
	visioPictureInsertCommand,
	visioSvgRasterSide,
} from 'ooxml-core/visio/ui';
import { pickOfficeIcon } from '../form/icon-picker';
import { localObjectIconBytes, pickLocalModelObject } from '../form/local-model-object';
import { rasterizeSvg } from '../picture-svg';
import { normalizeVisioLocale, translateRibbonText } from './ribbon-locale';

export interface InsertFileTarget {
	readonly root: ShadowRoot;
	readonly page: VisioPage;
	readonly locale: string;
	/** The page as it is now, if it still shows and can be edited after a dialog. */
	readonly live: () => VisioPage | undefined;
	/** Refused when the drawing changed since the command, or since `shown` was read. */
	readonly insert: (commands: readonly VisioEdit[], message: string, shown?: VisioPage) => void;
	readonly announce: (message: string) => void;
}

/** The PNG desktop Visio shows for an SVG that passed inspection, which refuses active content. */
async function drawSvg(svg: Uint8Array, side: number): Promise<Uint8Array> {
	for (let size = side; ; size /= 2) {
		const { png } = await rasterizeSvg(svg, size);
		if (png.byteLength <= VISIO_PICTURE_MAX_BYTES || size < 256) return png;
	}
}

async function insertPicture(file: File, target: InsertFileTarget): Promise<void> {
	const { page, announce, insert } = target;
	if (file.size > VISIO_PICTURE_MAX_BYTES) {
		announce(`${file.name} is larger than the 8 MB picture limit.`);
		return;
	}
	let command;
	try {
		const bytes = new Uint8Array(await file.arrayBuffer());
		const info = inspectVisioPicture(bytes);
		const raster =
			info.mimeType === 'image/svg+xml'
				? await drawSvg(bytes, visioSvgRasterSide(page, info))
				: undefined;
		command = visioPictureInsertCommand(page, info, bytes, raster);
	} catch (error) {
		announce(
			`${file.name} cannot be inserted. ${error instanceof Error ? error.message : 'Unreadable picture.'}`,
		);
		return;
	}
	insert([command], `Inserted picture ${file.name}.`);
}

async function insertIcon({ root, live, insert, announce }: InsertFileTarget) {
	try {
		const icons = await pickOfficeIcon(root);
		const page = icons.length ? live() : undefined;
		if (page) insert(visioIconInsertCommands(page, icons), 'Inserted icons.', page);
	} catch {
		announce('Could not insert the icon.');
	}
}

async function insertObject(target: InsertFileTarget): Promise<void> {
	const { root, page, insert, announce } = target;
	const t = (text: string) => translateRibbonText(normalizeVisioLocale(target.locale), text);
	try {
		if (!target.live()) return;
		const item = await pickLocalModelObject(
			root,
			'object',
			{
				heading: t('Insert Object'),
				browse: t('Browse'),
				close: t('Close'),
				cancel: t('Cancel'),
				insert: t('Insert'),
				error: t('Choose a DOCX, XLSX or PPTX file without macros, up to 16 MiB.'),
			},
			VISIO_DOCUMENT_OBJECT_MAX_BYTES,
		);
		if (!item || item.kind !== 'object') return;
		const bytes = new Uint8Array(item.bytes);
		insert(
			[visioDocumentObjectInsertCommand(page, item.name, bytes, localObjectIconBytes(item))],
			t('Document embedded as an icon.'),
		);
	} catch {
		announce(t('The document could not be embedded.'));
	}
}

export function insertFile(item: 'icon' | 'object' | File, target: InsertFileTarget) {
	if (item === 'icon') return insertIcon(target);
	return item === 'object' ? insertObject(target) : insertPicture(item, target);
}
