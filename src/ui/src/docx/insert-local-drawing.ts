import type { PendingMediaPart } from 'ooxml-core/docx';
import { GLB_PART_CONTENT_TYPE } from 'ooxml-core/drawingml';
import type { EditorView } from 'prosemirror-view';
import { focusView } from './focus-view';
import type { InsertControllerHost } from './insert-controller';
import { translate, type EditorLocale } from './localization';
import { insertPicture, newPicturePartName } from './picture-commands';

/** Inserts a 3D model at the selection that requested the picker, once its files are validated. */
export async function insertLocalDrawing(
	view: EditorView,
	locale: EditorLocale,
	host: InsertControllerHost,
	pendingMedia: Map<string, PendingMediaPart>,
): Promise<void> {
	const parent = host.toolbar();
	if (!parent) return;
	const { doc, selection } = view.state;
	const current = () =>
		host.view() === view &&
		view.editable &&
		view.state.doc === doc &&
		view.state.selection.eq(selection);
	const t = (key: Parameters<typeof translate>[1]) => translate(locale, key);
	try {
		const { pickLocalModelObject } = await import('../form/local-model-object');
		if (!parent.isConnected || !current()) return;
		const item = await pickLocalModelObject(parent, 'model3d', {
			heading: t('3D Models'),
			browse: t('Browse…'),
			close: t('Close'),
			cancel: t('Cancel'),
			insert: t('Insert'),
			error: t(
				'This model cannot be inserted. Choose one valid GLB 2.0, OBJ, STL, PLY or 3MF file, up to 32 MB.',
			),
			hint: t(
				'For an OBJ model, select its MTL file and pictures with it. FBX files are not supported.',
			),
			partial: t(
				'Some of this model, such as textures, materials or curves, could not be converted and is left out.',
			),
		});
		if (item?.kind !== 'model3d' || !current()) return;
		const previewType = 'image/png';
		const previewName = (host.newMediaPartName ?? newPicturePartName)(previewType);
		const payload = {
			kind: 'model3d' as const,
			partName: `${previewName.slice(0, -4)}.glb`,
			metersPerModelUnit: item.metersPerModelUnit,
		};
		const previewBase64 = item.preview.split(',')[1];
		if (!previewBase64) throw new Error('Missing preview bytes');
		const previewBytes = Uint8Array.from(atob(previewBase64), (character) =>
			character.charCodeAt(0),
		);
		const stage = (name: string, part: PendingMediaPart) => {
			host.stageMedia?.(name, part);
			pendingMedia.set(name, part);
		};
		stage(payload.partName, {
			bytes: new Uint8Array(item.bytes),
			contentType: GLB_PART_CONTENT_TYPE,
		});
		stage(previewName, { bytes: previewBytes, contentType: previewType });
		const size = Math.min(Math.max(16, host.contentWidth()), 192);
		insertPicture(view, {
			partName: previewName,
			relId: '',
			contentType: previewType,
			payload,
			widthPx: size,
			heightPx: size,
			altText: item.name,
			title: item.name,
		});
		focusView(view);
	} catch {
		host.reportError(new Error(t('Could not insert the selected file.')));
	}
}
