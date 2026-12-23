import type { ShareDialogHost } from '../dialog/share-controller';
import type { FileRecovery } from '../files/file-recovery';
import { PROPERTY_FIELDS, type DocumentModel } from 'ooxml-core/docx';
import { icon } from './chrome-icons';
import type { DocumentStats } from 'ooxml-core/docx';
import { withExtension, wordOutputExtension, type FileCommand } from './file-commands';
import { pageSizeOf } from 'ooxml-core/docx';
import { sectionsOf } from './section-commands';
import type { BackstageOptions, BackstageOptionKey } from './backstage-options';
import type { ResolvedWordCustomization, WordRegionContext } from './customization';
import type { CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
import type { EditorLocale } from './localization';
import { signaturePanel } from '../notices/signature-chrome';
import type { QuickAccessPreferences } from '../chrome/quick-access';

/** What the File view needs from the editor; every value is read when a page opens. */
export interface BackstageHandlers {
	recovery?: FileRecovery;
	fileCommand(command: FileCommand, fileName?: string): void;
	close(): void;
	/** The collaboration session File > Share describes and stops. */
	sharing(): Pick<ShareDialogHost, 'state' | 'stop'>;
	summary(): {
		fileName: string;
		extension?: 'docx' | 'docm' | 'dotx' | 'dotm';
		binaryCopyAvailable?: boolean;
		model: DocumentModel;
		words: number;
		stats: DocumentStats;
		saveState: string;
	};
	options(): BackstageOptions;
	manageAddIns?(): void;
	/** Opens the user's dictionary at the host's spelling service. */
	customDictionary?(): void;
	macrosDisabled?(): boolean;
	setOption(key: BackstageOptionKey, value: string): void;
	quickAccess?: QuickAccessPreferences;
	refreshQuickAccess?(): void;
	/** Sets a document property (title, author, tags...); an empty value clears it. */
	setProperty(key: (typeof PROPERTY_FIELDS)[number], value: string): void;
	/** True for a read-only document: Info shows the properties without letting them change. */
	readOnly?(): boolean;
	/** The ribbon element, for listing its commands on Customize Ribbon. */
	ribbon(): HTMLElement | undefined;
	hiddenActions(): readonly string[];
	setHiddenActions(ids: string[]): void;
	/** The host customisation: hidden pages and host pages (`backstage.extraPages`). */
	customization(): ResolvedWordCustomization;
	/** The context of a host page's region. */
	regionContext(region: string): WordRegionContext;
	/** The cloud places File > Open offers next to this device (`fileProviders`). */
	fileProviders(): readonly CloudFileProvider[];
	/** A file chosen in a cloud place: loads it and closes the File view. */
	openCloudFile(file: CloudOpenedFile): Promise<void>;
	locale(): EditorLocale;
	/** Check for Issues > Inspect Document: closes the File view and opens the Document Inspector. */
	inspectDocument?(): void;
	/** The document's setting to remove personal information on every save, for turning it off. */
	personalInformation?: {
		/** False where the document cannot be changed as a whole (read-only, shared, protected). */
		canAllow(): boolean;
		/** Turns the setting off as one undoable step; false when it stayed on. */
		allow(): Promise<boolean>;
	};
}

export interface PageContext {
	handlers: BackstageHandlers;
	t(text: string): string;
	content: HTMLElement;
}

export const heading = (text: string, level: 'h2' | 'h3' = 'h2') => {
	const element = document.createElement(level);
	element.textContent = text;
	return element;
};
export const paragraph = (text: string, className = '') => {
	const element = document.createElement('p');
	element.textContent = text;
	if (className) element.className = className;
	return element;
};
export const primary = (label: string, onClick: () => void) => {
	const button = document.createElement('button');
	button.type = 'button';
	button.className = 'dve-backstage-primary';
	button.textContent = label;
	button.addEventListener('click', onClick);
	return button;
};
const labelled = (label: string, control: HTMLElement) => {
	const wrap = document.createElement('label');
	wrap.className = 'dve-backstage-field';
	const text = document.createElement('span');
	text.textContent = label;
	control.setAttribute('aria-label', label);
	wrap.append(text, control);
	return wrap;
};
/** A Word-style action card: a title, a description and one button. */
function card(title: string, description: string, action: HTMLElement): HTMLElement {
	const el = document.createElement('div');
	el.className = 'dve-backstage-card';
	const text = document.createElement('div');
	text.append(heading(title, 'h3'), paragraph(description, 'dve-backstage-muted'));
	el.append(text, action);
	return el;
}
const facts = (rows: Array<[string, string]>, t: (text: string) => string) => {
	const list = document.createElement('dl');
	list.className = 'dve-backstage-facts';
	for (const [label, value] of rows) {
		const term = document.createElement('dt');
		term.textContent = t(label);
		const detail = document.createElement('dd');
		detail.textContent = value;
		list.append(term, detail);
	}
	return list;
};

const PROPERTY_LABELS: ReadonlyArray<readonly [(typeof PROPERTY_FIELDS)[number], string]> = [
	['title', 'Title'],
	['subject', 'Subject'],
	['creator', 'Author'],
	['keywords', 'Tags'],
	['description', 'Comments'],
];

/** Word's editable Title, Subject, Author, Tags and Comments (`docProps/core.xml`). */
function propertyFields(
	model: DocumentModel,
	handlers: BackstageHandlers,
	t: (text: string) => string,
): HTMLElement {
	const list = document.createElement('div');
	list.className = 'dve-backstage-property-fields';
	for (const [key, label] of PROPERTY_LABELS) {
		const input = document.createElement('input');
		input.type = 'text';
		input.value = model.properties?.[key] ?? '';
		input.readOnly = handlers.readOnly?.() ?? false;
		input.addEventListener('change', () => handlers.setProperty(key, input.value));
		list.append(labelled(t(label), input));
	}
	return list;
}

/** Word's note under Inspect Document while each save removes personal information. */
function personalInformationCard(context: PageContext, model: DocumentModel): HTMLElement[] {
	const { handlers, t, content } = context;
	const setting = handlers.personalInformation;
	if (!setting || !model.packageInformation?.removePersonalInformation) return [];
	const allow = primary(t('Allow this information to be saved in your file'), () => {
		void setting.allow().then((allowed) => {
			if (!allowed) return;
			renderInfo(context);
			content.querySelector<HTMLElement>('.dve-backstage-card button')?.focus();
		});
	});
	allow.disabled = !setting.canAllow();
	return [
		card(
			t('Personal information'),
			t('Properties and personal information are removed from this file each time it is saved.'),
			allow,
		),
	];
}

export function renderInfo(context: PageContext): void {
	const { handlers, t, content } = context;
	const { fileName, model, stats, words, saveState } = handlers.summary();
	const section = sectionsOf(model)[0];
	const size = section ? pageSizeOf(section) : null;
	const status =
		saveState === 'dirty'
			? 'Unsaved changes'
			: saveState === 'saved-local'
				? 'Saved to this device'
				: 'Saved';
	const title = heading(fileName);
	title.classList.add('dve-backstage-title');
	const notes = document.createElement('ul');
	notes.className = 'dve-compatibility-notes';
	for (const warning of model.warnings) {
		const item = document.createElement('li');
		const text = document.createElement('span');
		text.textContent = warning;
		item.append(icon('warning'), text);
		notes.append(item);
	}
	if (!model.warnings.length) {
		const item = document.createElement('li');
		item.className = 'dve-compatibility-empty';
		item.textContent = t('No compatibility notes for this document.');
		notes.append(item);
	}
	const left = document.createElement('div');
	left.append(
		title,
		paragraph(t(status), 'dve-backstage-muted'),
		...signaturePanel(document, model.signatures, handlers.locale()),
		card(
			t('Inspect document'),
			t('Before publishing this file, check it for hidden properties and personal information.'),
			primary(t('Check for Issues'), () => handlers.inspectDocument?.()),
		),
		...personalInformationCard(context, model),
		paragraph(t('Compatibility notes'), 'dve-backstage-muted'),
		notes,
		heading(t('Manage document'), 'h3'),
		facts(
			[
				['Track changes', model.trackChanges ? t('On') : t('Off')],
				['Tracked changes', String(stats.revisions)],
				['Comments', String(stats.comments)],
			],
			t,
		),
	);
	const right = document.createElement('aside');
	right.className = 'dve-backstage-properties';
	right.append(heading(t('Properties'), 'h3'), propertyFields(model, handlers, t));
	right.append(
		facts(
			[
				['Words', String(words)],
				['Characters', String(stats.characters)],
				['Characters (with spaces)', String(stats.charactersWithSpaces)],
				['Paragraphs', String(stats.paragraphs)],
				['Tables', String(stats.tables)],
				['Sections', String(stats.sections)],
				['Page size', size ? size.toUpperCase() : t('Custom')],
				['Orientation', section?.orientation === 'landscape' ? t('Landscape') : t('Portrait')],
			],
			t,
		),
	);
	const layout = document.createElement('div');
	layout.className = 'dve-backstage-columns';
	layout.append(left, right);
	content.replaceChildren(heading(t('Info')), layout);
}

export function renderNew({ handlers, t, content }: PageContext): void {
	const blank = document.createElement('button');
	blank.type = 'button';
	blank.className = 'dve-backstage-tile';
	const preview = document.createElement('span');
	preview.className = 'dve-backstage-tile-preview';
	const label = document.createElement('span');
	label.textContent = t('Blank document');
	blank.append(preview, label);
	blank.setAttribute('aria-label', t('Blank document'));
	blank.addEventListener('click', () => {
		handlers.close();
		handlers.fileCommand('new');
	});
	content.replaceChildren(heading(t('New')), blank);
}

export function renderOpen(context: PageContext): void {
	const { handlers, t, content } = context;
	const device = () => [
		paragraph(t('Open a Word document (.docx or .doc) from this device.')),
		primary(t('Browse…'), () => {
			handlers.close();
			handlers.fileCommand('open');
		}),
		paragraph(t('Files are processed entirely in the browser.'), 'dve-backstage-muted'),
	];
	const page = heading(t('Open'));
	content.replaceChildren(page, ...device());
	const providers = handlers.fileProviders();
	if (!providers.length) return;
	// This device is there at once; the tabs of the cloud places join it when they have loaded.
	import('./backstage-open').then(
		({ renderOpenPlaces }) => {
			if (!page.isConnected) return;
			const focused = content.contains((content.getRootNode() as ShadowRoot).activeElement);
			renderOpenPlaces(context, providers, device, page);
			if (focused) content.querySelector('button')?.focus();
		},
		() => {
			const failed = paragraph(t('cloud.failed'));
			failed.setAttribute('role', 'alert');
			if (page.isConnected) content.append(failed);
		},
	);
}

export function renderSaveAs({ handlers, t, content }: PageContext): void {
	const { fileName, extension = 'docx', binaryCopyAvailable } = handlers.summary();
	const name = document.createElement('input');
	name.type = 'text';
	name.value = withExtension(fileName, extension);
	const format = document.createElement('select');
	const labels = {
		docx: 'Word Document (*.docx)',
		docm: 'Word Macro-Enabled Document (*.docm)',
		dotx: 'Word Template (*.dotx)',
		dotm: 'Word Macro-Enabled Template (*.dotm)',
	};
	for (const template of [false, true]) {
		const key = wordOutputExtension(template, extension.endsWith('m'));
		const option = document.createElement('option');
		option.value = key;
		option.textContent = t(labels[key]);
		format.append(option);
	}
	if (binaryCopyAvailable) {
		const option = document.createElement('option');
		option.value = 'doc';
		option.textContent = t('Word 97-2003 Document (*.doc)');
		format.append(option);
	}
	const limits = paragraph(
		t(
			'Downloads a separate .doc copy with supported text, formatting and VBA edits. Keep the original file.',
		),
		'dve-backstage-muted',
	);
	limits.hidden = true;
	format.value = extension;
	format.addEventListener('change', () => {
		limits.hidden = format.value !== 'doc';
		if (name.value.trim()) name.value = withExtension(name.value.trim(), format.value);
	});
	const save = () => {
		if (!name.value.trim()) return;
		const target = withExtension(name.value.trim(), format.value);
		handlers.close();
		handlers.fileCommand('saveAs', target);
	};
	name.addEventListener('keydown', (event) => {
		if (event.key === 'Enter') save();
	});
	content.replaceChildren(
		heading(t('Save As')),
		paragraph(t('Save a copy of this document to your device.'), 'dve-backstage-muted'),
		labelled(t('File name'), name),
		labelled(t('Format'), format),
		limits,
		primary(t('Save'), save),
	);
}

export function renderPrint({ handlers, t, content }: PageContext): void {
	const { model } = handlers.summary();
	const section = sectionsOf(model)[0];
	const inches = (twips: number) => `${(twips / 1440).toFixed(2).replace(/\.?0+$/, '')}"`;
	content.replaceChildren(
		heading(t('Print')),
		primary(t('Print'), () => {
			handlers.close();
			handlers.fileCommand('print');
		}),
		facts(
			[
				[
					'Paper size',
					section
						? `${pageSizeOf(section)?.toUpperCase() ?? t('Custom')} (${inches(section.pageWidthTwips)} × ${inches(section.pageHeightTwips)})`
						: '',
				],
				['Orientation', section?.orientation === 'landscape' ? t('Landscape') : t('Portrait')],
			],
			t,
		),
		paragraph(
			t(
				'Printing uses the browser print dialog. Page breaks come from Print Layout, which approximates Word.',
			),
			'dve-backstage-muted',
		),
	);
}

export function renderExport({ handlers, t, content }: PageContext): void {
	const { extension = 'docx' } = handlers.summary();
	const copy = t('Save a copy as DOCX').replace(/docx/i, extension.toUpperCase());
	const run = (command: FileCommand) => () => {
		handlers.close();
		handlers.fileCommand(command);
	};
	content.replaceChildren(
		heading(t('Export')),
		card(
			t('Create a PDF'),
			t('Save the document as a PDF with selectable text, with the pages of Print Layout.'),
			primary(t('Create PDF'), run('exportPdf')),
		),
		card(
			copy,
			t('Download the document as a Word .docx file.').replace(/\.docx/i, `.${extension}`),
			primary(copy, run('export')),
		),
		card(
			t('Export as plain text'),
			t('Download the text only, without formatting, pictures or notes.'),
			primary(t('Export as plain text'), run('exportText')),
		),
	);
}
