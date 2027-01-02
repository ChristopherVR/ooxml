import { GLB_MIME } from 'ooxml-core/drawingml';
import {
	MAX_LOCAL_OBJECT_BYTES,
	readEmbeddableOfficePackage,
	type EmbeddableOfficePackage,
} from 'ooxml-core/opc';

import { withTokens } from '../base';
import { createInsertDialogFrame } from '../dialog/insert-dialog-frame';
import css from './local-model-object.css?raw';

const filePickerStyles = withTokens(css);

type LocalObjectKind = 'model3d' | 'object';

interface LocalObjectFile {
	name: string;
	bytes: ArrayBuffer;
	/** A PNG icon for use in the product and as an unsupported-renderer fallback. */
	preview: string;
}

export type LocalModelObject = LocalObjectFile &
	(
		| {
				kind: 'model3d';
				mime: typeof GLB_MIME;
				/** Fits the model to the default camera when the drawing is written. */
				metersPerModelUnit: number;
		  }
		| { kind: 'object'; format: EmbeddableOfficePackage }
	);

interface LocalObjectLabels {
	heading: string;
	browse: string;
	close: string;
	cancel: string;
	insert: string;
	error: string;
	/** For a model that is valid, but larger or of more parts than can be inserted; else `error`. */
	tooLarge?: string;
	/** For a model: which files go together, and which are not read. */
	hint?: string;
	/** For a model: said before Insert when part of the picked model could not be converted. */
	partial?: string;
}

const ACCEPT: Record<LocalObjectKind, string> = {
	model3d: '.glb,.obj,.stl,.ply,.3mf,.mtl,.png,.jpg,.jpeg',
	object: '.docx,.xlsx,.pptx',
};
const FORMATS: Record<LocalObjectKind, string> = {
	model3d: 'GLB, OBJ, STL, PLY, 3MF',
	object: 'DOCX, XLSX, PPTX',
};

/**
 * Pick local files without fetching their contents or accepting external model resources. A model
 * is converted as soon as it is picked, so the dialog says what it loses while there is a choice.
 */
export function pickLocalModelObject(
	host: HTMLElement | ShadowRoot,
	kind: LocalObjectKind,
	labels: LocalObjectLabels,
	maxBytes = MAX_LOCAL_OBJECT_BYTES,
): Promise<LocalModelObject | undefined> {
	const doc = host.ownerDocument;
	const body = doc.createElement('div');
	body.className = 'office-local-object-picker';
	const style = doc.createElement('style');
	style.textContent = filePickerStyles;

	const browse = doc.createElement('button');
	browse.type = 'button';
	browse.textContent = labels.browse;

	const input = doc.createElement('input');
	input.type = 'file';
	input.hidden = true;
	input.setAttribute('aria-label', labels.browse);
	input.accept = ACCEPT[kind];
	input.multiple = kind === 'model3d';

	const types = doc.createElement('p');
	types.textContent = FORMATS[kind];
	const hint = doc.createElement('p');
	hint.textContent = labels.hint ?? '';
	hint.hidden = !labels.hint;
	const picked = doc.createElement('div');
	picked.setAttribute('role', 'status');
	const filename = doc.createElement('div');
	const note = doc.createElement('div');
	picked.append(filename, note);
	const status = doc.createElement('div');
	status.setAttribute('role', 'alert');
	body.append(style, browse, input, types, hint, picked, status);

	return new Promise((resolve) => {
		let busy = false;
		let model: LocalModelObject | undefined;
		const frame = createInsertDialogFrame(
			host,
			body,
			() => void insert(),
			() => {
				resolve(undefined);
				frame.dialog.remove();
			},
		);
		function sync() {
			// A disabled button would drop the keyboard focus that is on it while a model is read.
			browse.disabled = busy && kind === 'object';
			browse.setAttribute('aria-disabled', String(busy));
			body.setAttribute('aria-busy', String(busy));
			frame.sync(
				labels.heading,
				labels.close,
				labels.cancel,
				labels.insert,
				!busy && (kind === 'model3d' ? !!model : !!input.files?.length),
			);
		}
		async function readModel(files: readonly File[]) {
			model = undefined;
			if (!files.length) return sync();
			busy = true;
			sync();
			try {
				const { item, partial } = await modelObject(doc, files, maxBytes);
				model = item;
				if (partial) note.textContent = labels.partial ?? '';
			} catch (cause) {
				const { code } = Object(cause) as { code?: unknown };
				status.textContent = (code === 'too-large' && labels.tooLarge) || labels.error;
			} finally {
				busy = false;
				sync();
			}
		}
		async function insert() {
			if (model) {
				resolve(model);
				frame.dialog.close();
				return;
			}
			const file = input.files?.[0];
			if (!file || busy || kind === 'model3d') return;
			busy = true;
			status.textContent = '';
			sync();
			try {
				if (file.size > maxBytes) throw new Error(labels.error);
				const item = await officeObject(doc, file);
				if (frame.dialog.open && frame.dialog.isConnected) {
					resolve(item);
					frame.dialog.close();
				}
			} catch {
				status.textContent = labels.error;
			} finally {
				busy = false;
				sync();
				if (!frame.dialog.isConnected) resolve(undefined);
			}
		}
		browse.addEventListener('click', () => {
			if (!busy) input.click();
		});
		input.addEventListener('change', () => {
			const files = Array.from(input.files ?? []);
			filename.textContent = files.map(({ name }) => name).join(', ');
			note.textContent = '';
			status.textContent = '';
			if (kind === 'model3d') void readModel(files);
			else sync();
		});
		sync();
		frame.dialog.show();
	});
}

/** The converter loads with the first model someone picks. */
async function modelObject(
	doc: Document,
	files: readonly File[],
	maxBytes: number,
): Promise<{ item: LocalModelObject; partial: boolean }> {
	const size = files.reduce((sum, file) => sum + file.size, 0);
	if (size > Math.min(maxBytes, MAX_LOCAL_OBJECT_BYTES))
		throw Object.assign(new Error('Invalid file size'), { code: 'too-large' });
	const [{ importModel }, picked] = await Promise.all([
		import('ooxml-core/drawingml/model-import'),
		Promise.all(
			files.map(async (file) => ({
				name: file.name,
				bytes: new Uint8Array(await file.arrayBuffer()),
			})),
		),
	]);
	const { name, glb, metersPerModelUnit, losses } = await importModel(picked);
	return {
		item: {
			kind: 'model3d',
			name,
			bytes: new Uint8Array(glb).buffer,
			mime: GLB_MIME,
			metersPerModelUnit,
			preview: iconPreview(doc, extensionOf(name).toUpperCase()),
		},
		partial: losses.materials || losses.geometry,
	};
}

const extensionOf = (name: string): string => name.split('.').pop()?.toLowerCase() ?? '';

async function officeObject(doc: Document, file: File): Promise<LocalModelObject> {
	if (file.size < 1 || file.size > MAX_LOCAL_OBJECT_BYTES) throw new Error('Invalid file size');
	const extension = extensionOf(file.name);
	// Only a drawing still inserts objects here, and it does not take another drawing.
	if (extension === 'vsdx') throw new Error('Unsupported object type');
	const bytes = await file.arrayBuffer();
	const format = await readEmbeddableOfficePackage(bytes, extension);
	return {
		kind: 'object',
		name: file.name,
		bytes,
		format,
		preview: iconPreview(doc, format.extension.toUpperCase()),
	};
}

export function localObjectIconBytes(item: LocalModelObject): Uint8Array {
	const png = atob(item.preview.slice('data:image/png;base64,'.length));
	return Uint8Array.from(png, (letter) => letter.charCodeAt(0));
}

function iconPreview(doc: Document, extension: string): string {
	const canvas = doc.createElement('canvas');
	canvas.width = 160;
	canvas.height = 160;
	const ctx = canvas.getContext('2d');
	if (!ctx) throw new Error('Could not render object preview');
	ctx.fillStyle = '#f1f5f9';
	ctx.fillRect(18, 12, 124, 136);
	ctx.strokeStyle = '#334155';
	ctx.lineWidth = 3;
	ctx.strokeRect(18, 12, 124, 136);
	ctx.fillStyle = '#334155';
	ctx.font = 'bold 24px sans-serif';
	ctx.textAlign = 'center';
	ctx.fillText(extension, 80, 88, 110);
	return canvas.toDataURL('image/png');
}
