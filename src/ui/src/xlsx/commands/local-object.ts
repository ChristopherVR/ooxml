import { pictureAnchorAt } from 'ooxml-core/xlsx';
import {
	editing,
	icon,
	sheetLocked,
	target,
	type Command,
	type EditorContext,
} from 'ooxml-core/xlsx/ui';
import { loadDialog } from '../dialogs/on-demand';
import { downloadBytes } from '../file-commands';
import { warnLocalObject } from './object-sharing';

const loadObjects = (ctx: EditorContext) => loadDialog(ctx, () => import('./office-object'));

async function insertModel(ctx: EditorContext): Promise<void> {
	const current = target(ctx);
	if (!current) return;
	const loaded = await loadDialog(ctx, () => import('../../form/local-model-object'));
	const live = () => {
		const active = target(ctx);
		return (
			!ctx.readOnly() &&
			active?.session === current.session &&
			active.ws === current.ws &&
			!sheetLocked(ctx, 'objects')
		);
	};
	if (!loaded || !live()) return;
	const t = (key: string) => ctx.t(key);
	const error = t(
		'This model cannot be inserted. Choose one valid GLB 2.0, OBJ, STL, PLY or 3MF file, up to 32 MB.',
	);
	try {
		const item = await loaded.pickLocalModelObject(ctx.root, 'model3d', {
			heading: t('3D Models'),
			browse: t('Browse...'),
			close: t('Close'),
			cancel: t('Cancel'),
			insert: t('Insert'),
			error,
			tooLarge: t('This model is too large. Choose one with fewer parts, up to 32 MB.'),
			hint: t(
				'For an OBJ model, select its MTL file and pictures with it. FBX files are not supported.',
			),
			partial: t(
				'Some of this model, such as textures, materials or curves, could not be converted and is left out.',
			),
		});
		if (!item || !live()) return;
		const bytes = new Uint8Array(item.bytes);
		const preview = loaded.localObjectIconBytes(item);
		const anchor = pictureAnchorAt(current.active, 160, 160);
		const drawing = current.session.insertLocalObject(current.sheet, {
			...item,
			bytes,
			preview,
			anchor,
		});
		ctx.selection.set({ drawing });
		const model = current.ws.drawings[drawing];
		if (model?.kind === 'model3d') warnLocalObject(ctx, model);
	} catch {
		ctx.toast(error, 'error');
	}
}

export function selectedEmbeddedObject(ctx: EditorContext) {
	const current = target(ctx);
	const index = ctx.selection.get().drawing;
	const drawing = index === undefined ? undefined : current?.ws.drawings[index];
	return drawing?.kind === 'embeddedObject' ? drawing : undefined;
}

export function localObjectCommands(): Command[] {
	return [
		editing({
			id: 'insert.3d-models',
			label: '3D Models',
			icon: icon('picture'),
			lock: 'objects',
			run: insertModel,
		}),
		editing({
			id: 'insert.object',
			label: 'Object',
			icon: 'open',
			lock: 'objects',
			unavailable: (ctx) =>
				sheetLocked(ctx, 'objects') ? 'This sheet or workbook is protected.' : undefined,
			run: async (ctx) => (await loadObjects(ctx))?.insertOfficeObject(ctx),
		}),
		{
			id: 'drawing.edit-object',
			label: 'Edit Object',
			icon: 'open',
			enabled: (ctx) => !!selectedEmbeddedObject(ctx),
			run: async (ctx) => {
				const drawing = selectedEmbeddedObject(ctx);
				if (drawing) await (await loadObjects(ctx))?.openEmbeddedObject(ctx, drawing);
			},
		},
		{
			id: 'drawing.download-embedded',
			label: 'Download Embedded File',
			icon: 'save',
			enabled: (ctx) => !!selectedEmbeddedObject(ctx),
			run: (ctx) => {
				const drawing = selectedEmbeddedObject(ctx);
				if (!drawing) return;
				const bytes = ctx.session()?.workbook.source?.parts.get(drawing.partName);
				if (!bytes) return;
				const extension = drawing.partName.split('.').pop();
				const name =
					extension && !drawing.name.toLowerCase().endsWith('.' + extension)
						? drawing.name + '.' + extension
						: drawing.name;
				downloadBytes(ctx.host.ownerDocument, bytes, name, drawing.contentType);
			},
		},
	];
}
