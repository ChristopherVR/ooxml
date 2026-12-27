import {
	createOfficeObject,
	OFFICE_OBJECT_KINDS,
	officeObjectFormat,
	type OfficeObjectKind,
} from 'ooxml-core/office-object';
import {
	MAX_LOCAL_OBJECT_BYTES,
	readEmbeddableOfficePackage,
	type EmbeddableOfficePackage,
} from 'ooxml-core/opc';
import { withTokens } from '../base';
import { createInsertDialogFrame } from '../dialog/insert-dialog-frame';
import { displayLanguageFor } from '../language-scope';
import css from './insert-object-dialog.css?raw';
import { objectPreview, type ObjectPreview } from './object-preview';
import { objectText } from './strings';

/** An Office file to embed, with the picture its container shows of it. */
export interface PickedOfficeObject {
	name: string;
	format: EmbeddableOfficePackage;
	bytes: Uint8Array;
	preview: ObjectPreview;
	/** Made by Create New: the editor opens it as soon as it is in the document. */
	created: boolean;
}

export interface InsertObjectOptions {
	locale?: string | undefined;
	/** The heading, when the editor's own command has another name than "Insert Object". */
	heading?: string;
}

const styles = withTokens(css);
let dialogs = 0;

const extensionOf = (name: string) => name.split('.').pop() ?? '';

/**
 * Insert > Object: Create New with the kinds of file this package can write and edit, and Create
 * from File. Nothing is fetched, and a file is read only once Insert is chosen. Resolves with
 * `undefined` when the dialog is closed.
 */
export function pickOfficeObject(
	host: HTMLElement | ShadowRoot,
	{ locale, heading }: InsertObjectOptions = {},
): Promise<PickedOfficeObject | undefined> {
	const doc = host.ownerDocument;
	const t = objectText(locale ?? displayLanguageFor('host' in host ? host.host : host, doc));
	const id = `office-insert-object-${++dialogs}`;
	const body = doc.createElement('div');
	body.className = 'office-insert-object';
	const style = doc.createElement('style');
	style.textContent = styles;

	const tabs = doc.createElement('div');
	tabs.className = 'tabs';
	tabs.setAttribute('role', 'tablist');
	const tab = (name: 'new' | 'file', label: string) => {
		const button = doc.createElement('button');
		button.type = 'button';
		button.id = `${id}-tab-${name}`;
		button.textContent = label;
		button.setAttribute('role', 'tab');
		button.setAttribute('aria-controls', `${id}-${name}`);
		const panel = doc.createElement('div');
		panel.id = `${id}-${name}`;
		panel.className = 'panel';
		panel.setAttribute('role', 'tabpanel');
		panel.setAttribute('aria-labelledby', button.id);
		tabs.append(button);
		return { name, button, panel };
	};
	const createNew = tab('new', t('Create New'));
	const fromFile = tab('file', t('Create from File'));
	const pages = [createNew, fromFile] as const;

	const typeLabel = doc.createElement('label');
	typeLabel.htmlFor = `${id}-type`;
	typeLabel.textContent = t('Object type');
	const types = doc.createElement('select');
	types.id = typeLabel.htmlFor;
	types.size = OFFICE_OBJECT_KINDS.length;
	for (const kind of OFFICE_OBJECT_KINDS) types.add(new Option(t(kind), kind));
	types.selectedIndex = 0;
	createNew.panel.append(typeLabel, types);

	const browse = doc.createElement('button');
	browse.type = 'button';
	browse.className = 'browse';
	browse.textContent = t('Browse...');
	const input = doc.createElement('input');
	input.type = 'file';
	input.hidden = true;
	input.setAttribute('aria-label', t('Browse...'));
	input.accept = OFFICE_OBJECT_KINDS.map((kind) => `.${kind}`).join(',');
	const formats = doc.createElement('p');
	formats.textContent = 'DOCX, XLSX, PPTX, VSDX';
	const filename = doc.createElement('div');
	filename.setAttribute('role', 'status');
	fromFile.panel.append(browse, input, formats, filename);

	const iconLabel = doc.createElement('label');
	iconLabel.className = 'icon-choice';
	const icon = doc.createElement('input');
	icon.type = 'checkbox';
	iconLabel.append(icon, t('Display as icon'));
	const result = doc.createElement('p');
	result.id = `${id}-result`;
	icon.setAttribute('aria-describedby', result.id);
	const status = doc.createElement('div');
	status.className = 'error';
	status.setAttribute('role', 'alert');
	body.append(style, tabs, createNew.panel, fromFile.panel, iconLabel, result, status);

	return new Promise((resolve) => {
		let page: (typeof pages)[number] = createNew;
		let busy = false;
		const frame = createInsertDialogFrame(
			host,
			body,
			() => void insert(),
			() => {
				resolve(undefined);
				frame.dialog.remove();
			},
		);
		frame.dialog.style.setProperty('--office-dialog-width', 'min(460px, calc(100vw - 32px))');
		function sync() {
			for (const each of pages) {
				const selected = each === page;
				each.button.setAttribute('aria-selected', String(selected));
				each.button.tabIndex = selected ? 0 : -1;
				each.panel.hidden = !selected;
			}
			result.textContent = t(
				icon.checked
					? 'The object shows as an icon with its name.'
					: 'The object shows its content in this file.',
			);
			body.setAttribute('aria-busy', String(busy));
			frame.sync(
				heading ?? t('Insert Object'),
				t('Close'),
				t('Cancel'),
				t('Insert'),
				!busy && (page === createNew ? types.selectedIndex >= 0 : !!input.files?.length),
			);
		}
		function show(next: (typeof pages)[number]) {
			page = next;
			status.textContent = '';
			sync();
		}
		async function read(): Promise<PickedOfficeObject | undefined> {
			if (page === createNew) {
				const kind = types.value as OfficeObjectKind;
				const bytes = await createOfficeObject(kind);
				const name = t(kind);
				const preview = await objectPreview(bytes, kind, name, icon.checked);
				return { name, format: officeObjectFormat(kind), bytes, preview, created: true };
			}
			const file = input.files?.[0];
			if (!file) return undefined;
			if (!file.size || file.size > MAX_LOCAL_OBJECT_BYTES) throw new Error('Invalid file size');
			const bytes = new Uint8Array(await file.arrayBuffer());
			const format = await readEmbeddableOfficePackage(bytes, extensionOf(file.name));
			const preview = await objectPreview(bytes, format.extension, file.name, icon.checked);
			return { name: file.name, format, bytes, preview, created: false };
		}
		async function insert() {
			if (busy) return;
			busy = true;
			status.textContent = '';
			sync();
			try {
				const picked = await read();
				if (picked && frame.dialog.open && frame.dialog.isConnected) {
					resolve(picked);
					frame.dialog.close();
				}
			} catch {
				status.textContent = t(
					page === createNew
						? 'The object could not be created. Try again.'
						: 'Choose a valid Word, Excel, PowerPoint or Visio file without macros, up to 32 MB.',
				);
			} finally {
				busy = false;
				sync();
			}
		}
		for (const each of pages) each.button.addEventListener('click', () => show(each));
		tabs.addEventListener('keydown', (event) => {
			const next =
				event.key === 'Home'
					? createNew
					: event.key === 'End'
						? fromFile
						: event.key === 'ArrowLeft' || event.key === 'ArrowRight'
							? pages.find((each) => each !== page)
							: undefined;
			if (!next) return;
			event.preventDefault();
			show(next);
			next.button.focus();
		});
		types.addEventListener('change', sync);
		types.addEventListener('dblclick', () => void insert());
		types.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			void insert();
		});
		icon.addEventListener('change', sync);
		browse.addEventListener('click', () => input.click());
		input.addEventListener('change', () => {
			filename.textContent = input.files?.[0]?.name ?? '';
			show(fromFile);
		});
		sync();
		frame.dialog.show();
	});
}
