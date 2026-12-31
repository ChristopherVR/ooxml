import { scrollMotion } from '../chrome/motion';
import { reapplyRibbonVisibility } from './ribbon-visibility';
import { commitStyleEdit, selectionStyle } from './style-commands';
import {
	allowedCharacterStyles,
	allowedParagraphStyles,
	isGalleryStyle,
	latentStyleChoices,
	listedStyles,
	styleCatalogsOf,
	styleDisplayName,
	stylesForApply,
	type DocumentModel,
	type LatentStyleChoice,
	type StyleMetadata,
} from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { characterStyleAtSelection } from './character-style-picker';
import { emit } from './events';
import { readableParagraph } from './model-adapter';
import { translate, translateTemplate, type EditorLocale } from './localization';
import { ribbonIcon, type RibbonIcon } from './ribbon-icons';
import { launcher, row } from './ribbon-parts';
import { closeRibbonPopover } from './ribbon-popover';
import {
	recommendedCharacterStyles,
	recommendedStyles,
	syncStyleGallery,
	type GalleryStyle,
} from './style-gallery';
import { createStylesPane, type StylesPane } from './styles-pane';
import { localizedStyleName } from './builtin-style-names';
import { openStylesGallery, type StylesData } from './styles-popover';
import { selectedParagraphs } from './selected-nodes';

interface Latest {
	view: EditorView;
	model: DocumentModel;
	locale: EditorLocale;
	canAuthor: boolean;
}

const openDialogs = new WeakMap<HTMLElement, HTMLElement>();
const styleGroups = new WeakMap<HTMLElement, ReturnType<typeof build>>();

/** Scrolls the gallery by roughly one tile and a half per press. */
const TILE_STEP = 170;

function stripButton(label: string, icon: RibbonIcon): HTMLButtonElement {
	const button = document.createElement('button');
	button.type = 'button';
	button.className = 'style-strip-button';
	button.setAttribute('aria-label', label);
	button.title = label;
	button.append(ribbonIcon(icon, 12));
	button.addEventListener('mousedown', (event) => event.preventDefault());
	return button;
}

function build(toolbar: HTMLElement, latest: Latest) {
	const { locale } = latest;
	const group = document.createElement('div');
	group.className = 'ribbon-group';
	group.dataset.label = 'Styles';
	group.dataset.caption = translate(locale, 'Styles');
	group.dataset.stylesGroup = '';
	group.setAttribute('role', 'group');
	group.setAttribute(
		'aria-label',
		translateTemplate(locale, 'ribbon.groupControls', { group: group.dataset.caption }),
	);
	const gallery = document.createElement('div');
	gallery.className = 'ribbon-gallery';
	gallery.setAttribute('role', 'group');
	gallery.dataset.styleGallery = '';
	gallery.addEventListener(
		'wheel',
		(event) => {
			if (Math.abs(event.deltaY) <= Math.abs(event.deltaX)) return;
			gallery.scrollLeft += event.deltaY;
			event.preventDefault();
		},
		{ passive: false },
	);
	const previous = stripButton(translate(locale, 'Previous styles'), 'chevronLeft');
	const next = stripButton(translate(locale, 'Next styles'), 'chevronRight');
	const more = stripButton(translate(locale, 'More styles'), 'stylesMoreArrow');
	previous.addEventListener('click', () =>
		gallery.scrollBy({ left: -TILE_STEP, behavior: scrollMotion() }),
	);
	next.addEventListener('click', () =>
		gallery.scrollBy({ left: TILE_STEP, behavior: scrollMotion() }),
	);
	const strip = document.createElement('div');
	strip.className = 'style-strip';
	strip.append(previous, next, more);
	// The select is the styles' state holder (value, disabled, options for every style); the
	// gallery, the expanded gallery and the pane are how a person changes it.
	const state = document.createElement('div');
	state.hidden = true;
	state.dataset.styleState = '';
	const select = document.createElement('select');
	select.dataset.paragraphStyles = '';
	state.append(select);
	const pane = createStylesPane(() => (paneLauncher.ariaPressed = 'false'));
	const paneLauncher = launcher(translate(locale, 'Styles pane'), { type: 'search' });
	paneLauncher.removeAttribute('data-action');
	paneLauncher.setAttribute('aria-pressed', 'false');
	const showPane = () => {
		pane.open();
		paneLauncher.setAttribute('aria-pressed', 'true');
		render();
	};
	paneLauncher.addEventListener('click', () => {
		if (pane.isOpen) pane.close();
		else showPane();
	});
	toolbar.parentElement?.querySelector('.dve-body')?.append(pane.element);
	group.append(row(gallery, strip), state, paneLauncher);

	const apply = (value: string) => {
		const { view, model } = latest;
		if (!view.editable) return;
		const catalogs = value
			? stylesForApply(styleCatalogsOf(model), model.latentStyles, value, model.numberingCatalog)
			: undefined;
		if (value && !model.paragraphStyles?.styles[value] && !catalogs) return;
		let tr = view.state.tr;
		if (catalogs) tr = tr.setDocAttribute('styleCatalogs', catalogs);
		for (const pos of selectedParagraphs(view.state)) tr = tr.setNodeAttribute(pos, 'style', value);
		if (tr.docChanged) view.dispatch(tr);
		view.focus();
	};
	select.addEventListener('change', () => apply(select.value));
	gallery.addEventListener('dve-choose-style', (event) =>
		apply((event as CustomEvent<string>).detail),
	);
	const data = (): StylesData => currentData(group, latest, apply, { select, pane, showPane });
	function render() {
		pane.render(data(), latest.locale);
	}
	more.addEventListener('click', () => {
		if (more.getAttribute('aria-expanded') === 'true') return closeRibbonPopover();
		openStylesGallery(more, data(), closeRibbonPopover);
	});
	// The overflow panel moves the live controls out of the group while it is open.
	return { group, select, gallery, pane, latest, render };
}

/** The state the gallery, popover and pane draw from, for the current view and model. */
function currentData(
	group: HTMLElement,
	latest: Latest,
	applyParagraph: (id: string) => void,
	controls: { select: HTMLSelectElement; pane: StylesPane; showPane: () => void },
): StylesData {
	const { view, model, locale } = latest;
	const definitions = allowedParagraphStyles(model);
	const normal = definitions.find((style) => style.isDefault);
	const mayAuthor = () =>
		latest.canAuthor && latest.view.editable && !openDialogs.get(group)?.isConnected;
	const author = async (modify: boolean) => {
		if (!mayAuthor()) return;
		const asked = latest.view;
		const { createStyleDialog } = await import('./style-dialog');
		// The document, the right to edit or the open dialog may have changed while it loaded.
		if (!mayAuthor() || latest.view !== asked || !group.isConnected) return;
		const { model, view, locale } = latest;
		const dialog = createStyleDialog({
			model,
			locale,
			modify,
			selection: selectionStyle(view, model),
			submit: (edit) =>
				latest.view === view && latest.canAuthor && commitStyleEdit(view, latest.model, edit),
		});
		const host = controls.pane.element.parentElement ?? group;
		openDialogs.set(group, dialog.element);
		host.append(dialog.element);
		dialog.open();
	};
	const latent = latentStyleChoices(model, model.latentStyles);
	const offered = [...definitions, ...latent.filter((style) => style.kind === 'paragraph')];
	const all: GalleryStyle[] = [
		defaultEntry(normal, locale),
		...listedStyles(offered.filter((style) => !style.isDefault)).map(galleryEntry(locale)),
	];
	const characterDefinitions = listedStyles([
		...allowedCharacterStyles(model),
		...latent.filter((style) => style.kind === 'character'),
	]);
	const characters = characterDefinitions.map(galleryEntry(locale));
	return {
		paragraph: galleryStyles(all, offered),
		character: galleryCharacterStyles(characterDefinitions, definitions, locale),
		allParagraph: all,
		allCharacter: characters,
		selectedParagraph: String(
			readableParagraph(view.state.selection.$from.parent.attrs).style ?? '',
		),
		selectedCharacter: characterStyleAtSelection(view),
		model: withLatentStyles(model, latent),
		disabled: controls.select.disabled,
		canAuthor: latest.canAuthor && view.editable,
		canModify:
			definitions.length > 0 ||
			characters.length > 0 ||
			Object.keys(model.tableStyles?.styles ?? {}).length > 0,
		author: (modify) =>
			void author(modify).catch((error) =>
				emit(group, 'document-error', error instanceof Error ? error : new Error(String(error))),
			),
		chooseParagraph: applyParagraph,
		chooseCharacter: (value) => emit(group, 'ribbon-action', { type: 'characterStyle', value }),
		clearFormatting: () => emit(group, 'ribbon-action', { type: 'clear' }),
		openPane: controls.showPane,
	};
}

/** Builds the Styles group on first use and keeps its gallery, tiles and state select current. */
export function syncStylePicker(
	toolbar: HTMLElement,
	view: EditorView,
	model: DocumentModel,
	locale: EditorLocale,
	canAuthor = view.editable && !model.protection?.enforced,
): void {
	const latest: Latest = { view, model, locale, canAuthor };
	let controls = styleGroups.get(toolbar);
	if (!controls) {
		controls = build(toolbar, latest);
		styleGroups.set(toolbar, controls);
		const home = toolbar.querySelector('#dve-panel-home');
		home?.insertBefore(controls.group, home.querySelector('.ribbon-group[data-label="Editing"]'));
		controls.select.setAttribute('aria-label', translate(locale, 'styles.label'));
		// A saved Customize Ribbon layout also places and hides the group built late.
		reapplyRibbonVisibility(toolbar);
	}
	Object.assign(controls.latest, latest);
	const { select, gallery, render } = controls;
	select.setAttribute('aria-label', translate(locale, 'styles.label'));
	const definitions = allowedParagraphStyles(model);
	const selected = String(readableParagraph(view.state.selection.$from.parent.attrs).style ?? '');
	const latent = latentStyleChoices(model, model.latentStyles).filter(
		(style) => style.kind === 'paragraph',
	);
	const options = [
		{ id: '', name: translate(locale, 'styles.inherit') },
		...listedStyles([...definitions, ...latent]).map(galleryEntry(locale)),
	];
	if (selected && !options.some((style) => style.id === selected)) {
		const style = model.paragraphStyles?.styles[selected];
		options.push(style ? galleryEntry(locale)(style) : { id: selected, name: selected });
	}
	select.replaceChildren(
		...options.map((style) => new Option(style.label ?? style.name, style.id)),
	);
	select.value = selected;
	select.disabled = !view.editable || !definitions.length;
	const normal = definitions.find((style) => style.isDefault);
	const offered = [...definitions, ...latent];
	const tiles = galleryStyles(
		[
			defaultEntry(normal, locale),
			...listedStyles(offered.filter((style) => !style.isDefault)).map(galleryEntry(locale)),
		],
		offered,
	);
	syncStyleGallery(
		gallery,
		tiles,
		selected,
		withLatentStyles(model, latentStyleChoices(model, model.latentStyles)),
		(id) => {
			select.value = id;
			gallery.dispatchEvent(new CustomEvent('dve-choose-style', { detail: id }));
		},
		select.disabled,
	);
	render();
}

/** Removes the Styles group and its pane, so a new document builds them afresh. */
export function resetStylePicker(toolbar?: HTMLElement): void {
	if (!toolbar) return;
	const controls = styleGroups.get(toolbar);
	if (!controls) return;
	styleGroups.delete(toolbar);
	openDialogs.get(controls.group)?.remove();
	controls.pane.element.remove();
	controls.group.remove();
}

/** A style as the gallery, the pane and the list show it: its name, and its name in `locale`. */
const galleryEntry =
	(locale: EditorLocale) =>
	(style: StyleMetadata): GalleryStyle => {
		const name = styleDisplayName(style);
		const label = localizedStyleName(style, locale);
		return label === name ? { id: style.id, name } : { id: style.id, name, label };
	};

/** The first tile: the document's default paragraph style, or "Style default" without one. */
const defaultEntry = (normal: StyleMetadata | undefined, locale: EditorLocale): GalleryStyle =>
	normal?.name
		? { ...galleryEntry(locale)(normal), id: '', name: normal.name }
		: { id: '', name: translate(locale, 'styles.inherit') };

/** Whether the document marks its gallery styles (`w:qFormat`), as files Word saves do. */
const marksGallery = (definitions: readonly StyleMetadata[]) =>
	definitions.some((style) => style.quickFormat !== undefined);

/** The gallery tiles: Word's `w:qFormat` styles, or the name rules for unmarked documents. */
function galleryStyles(
	all: readonly GalleryStyle[],
	definitions: readonly StyleMetadata[],
): GalleryStyle[] {
	if (!marksGallery(definitions)) return recommendedStyles(all);
	const byId = new Map(definitions.map((style) => [style.id, style]));
	return all.filter((entry, index) => {
		const style = byId.get(entry.id);
		return index === 0 || (style !== undefined && isGalleryStyle(style, true));
	});
}

function galleryCharacterStyles(
	characters: readonly StyleMetadata[],
	paragraphs: readonly StyleMetadata[],
	locale: EditorLocale,
): GalleryStyle[] {
	const entry = galleryEntry(locale);
	if (!marksGallery([...paragraphs, ...characters]))
		return recommendedCharacterStyles(characters.map(entry));
	return characters.filter((style) => isGalleryStyle(style, true)).map(entry);
}

const previews = new WeakMap<object, DocumentModel>();
/** The model with every offered latent style created, so their tiles preview as Word draws them. */
function withLatentStyles(
	model: DocumentModel,
	latent: readonly LatentStyleChoice[],
): DocumentModel {
	if (!latent.length) return model;
	const key = model.characterStyles ?? model;
	const cached = previews.get(key);
	if (cached && latent.every((style) => defines(cached, style.id))) return cached;
	let catalogs = styleCatalogsOf(model);
	for (const style of latent)
		catalogs = stylesForApply(catalogs, model.latentStyles, style.id) ?? catalogs;
	const preview = { ...model, ...catalogs };
	previews.set(key, preview);
	return preview;
}
const defines = (model: DocumentModel, id: string) =>
	Boolean(model.paragraphStyles?.styles[id] ?? model.characterStyles?.styles[id]);
