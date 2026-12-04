// The SmartArt Design tab: Word's contextual tab for a selected SmartArt graphic. Add Shape (after,
// before, above, below), Promote, Demote, Move Up, Move Down and the Text Pane toggle edit the
// nodes through the shared core operations; Change Layout opens the shared picker. Word's
// SmartArt Styles and Change Colors mount the shared galleries and source-backed format commands.
// The tab is built with the ribbon from light modules only: its galleries are filled, and its
// commands run, by the SmartArt UI (`smartart-kit.ts`), which loads with the first diagram.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorState } from 'prosemirror-state';
import {
	DIAGRAM_ADD_SHAPE_COMMANDS,
	DIAGRAM_ADD_SHAPE_LABEL,
	DIAGRAM_DESIGN_COMMANDS,
	DIAGRAM_DESIGN_GROUPS,
	type DiagramDesignCommandKey,
} from 'ooxml-core/diagram/ui';
import { defineGallery, type OfficeGalleryPickEvent } from '../ribbon/gallery';
import { group, menuSelect, stack, tool } from './ribbon-parts';
import { isTabHidden, panelOf, selectTab, setTabHidden } from './ribbon-tab-api';
import { loadedSmartArtKit, loadSmartArtKit } from './smartart-loader';
import { parseDiagram, selectedDiagramNode } from './smartart-selection';

// The commands and labels are the shared SmartArt Design list (`ooxml-core/diagram`), which
// Excel's tab is built from too.
const ADD_SHAPE: Array<[string, string]> = DIAGRAM_ADD_SHAPE_COMMANDS.map((c) => [c.key, c.label]);
type AddKey = 'addAfter' | 'addBefore' | 'addAbove' | 'addBelow';
const label = (key: DiagramDesignCommandKey): string =>
	DIAGRAM_DESIGN_COMMANDS.find((command) => command.key === key)?.label ?? key;

/** An empty SmartArt Styles or Change Colors gallery; the SmartArt UI fills it and applies picks. */
export function smartArtFormatGallery(kind: 'colors' | 'style'): HTMLElement {
	defineGallery();
	const gallery = document.createElement('office-ui-gallery');
	gallery.dataset.smartartFormat = kind;
	gallery.addEventListener('office-gallery-pick', (event) => {
		const { itemId } = (event as OfficeGalleryPickEvent).detail;
		const kit = loadedSmartArtKit();
		if (kit) kit.pickSmartArtFormat(gallery, kind, itemId);
		else void loadSmartArtKit().then((loaded) => loaded.pickSmartArtFormat(gallery, kind, itemId));
	});
	return gallery;
}

export function buildSmartArtDesignPanel(panel: HTMLElement): void {
	panel.append(
		group(
			DIAGRAM_DESIGN_GROUPS.create,
			menuSelect(
				DIAGRAM_ADD_SHAPE_LABEL,
				'addShape',
				ADD_SHAPE,
				(value) => ({ type: 'smartArt', key: value as AddKey }),
				{ momentary: true },
			),
			tool(
				label('textPane'),
				'textPane',
				{ type: 'smartArt', key: 'textPane' },
				{ large: true, className: 'dve-smartart-text-pane-toggle' },
			),
			stack(
				tool(label('promote'), 'promote', { type: 'smartArt', key: 'promote' }, { inline: true }),
				tool(label('demote'), 'demote', { type: 'smartArt', key: 'demote' }, { inline: true }),
			),
			stack(
				tool(label('moveUp'), 'moveUp', { type: 'smartArt', key: 'moveUp' }, { inline: true }),
				tool(
					label('moveDown'),
					'moveDown',
					{ type: 'smartArt', key: 'moveDown' },
					{ inline: true },
				),
			),
		),
		group(
			DIAGRAM_DESIGN_GROUPS.layouts,
			tool(
				label('changeLayout'),
				'changeLayout',
				{ type: 'smartArt', key: 'changeLayout' },
				{ large: true },
			),
		),
		group('SmartArt Styles', smartArtFormatGallery('style'), smartArtFormatGallery('colors')),
	);
}

/** What the tab last showed, per ribbon: a refresh that changes none of it does nothing. */
interface Shown {
	node: ProseMirrorNode | undefined;
	editable: boolean;
	textPaneOpen: boolean;
	locale: string | undefined;
	/** Whether the galleries show the selected diagram (the SmartArt UI had loaded). */
	filled: boolean;
}
const shown = new WeakMap<HTMLElement, Shown>();

/** Fills the galleries for the selected diagram (or empties their selection when none is). */
function fillGalleries(toolbar: HTMLElement, node: ProseMirrorNode | undefined, editable: boolean) {
	const kit = loadedSmartArtKit();
	if (!kit) return false;
	const diagram = node && parseDiagram(node.attrs.diagram);
	kit.syncSmartArtFormatGalleries(
		toolbar,
		!diagram || !editable,
		diagram?.colorsId,
		diagram?.quickStyleId,
	);
	return true;
}

/**
 * Shows the tab while a SmartArt is selected (switching to it on entry), enables its commands when
 * the document can be edited and reflects the text pane's state on its toggle. Runs on every
 * editor refresh, so it returns at once when none of that changed (typing with no SmartArt
 * selected); the galleries are filled only when a SmartArt is selected, once the SmartArt UI has
 * loaded (it starts loading here if the diagram's own view has not started it).
 */
export function syncSmartArtDesign(
	toolbar: HTMLElement,
	state: EditorState,
	editable: boolean,
	textPaneOpen: boolean,
): void {
	const node = selectedDiagramNode(state);
	const locale = toolbar.dataset.editorLocale;
	const filled = Boolean(node && loadedSmartArtKit());
	const last = shown.get(toolbar);
	if (
		last &&
		last.node === node &&
		last.editable === editable &&
		last.textPaneOpen === textPaneOpen &&
		last.locale === locale &&
		last.filled === filled
	)
		return;
	const panel = panelOf(toolbar, 'smartart-design');
	if (!panel) return;
	const now: Shown = { node, editable, textPaneOpen, locale, filled };
	shown.set(toolbar, now);
	const selected = Boolean(node && parseDiagram(node.attrs.diagram));
	if (node && !filled)
		void loadSmartArtKit().then(
			() => {
				// Only if the same diagram is still selected; a later refresh fills the galleries otherwise.
				if (shown.get(toolbar) !== now) return;
				now.filled = fillGalleries(toolbar, node, now.editable);
			},
			() => undefined,
		);
	else if (last?.node || filled) fillGalleries(toolbar, node, editable);
	const entering = isTabHidden(panel) && selected;
	setTabHidden(toolbar, 'smartart-design', 'contextual', !selected);
	if (entering) selectTab(toolbar, 'smartart-design');
	for (const control of panel.querySelectorAll<HTMLButtonElement | HTMLSelectElement>(
		'button, select',
	))
		control.disabled = !selected || !editable;
	panel
		.querySelector('.dve-smartart-text-pane-toggle')
		?.setAttribute('aria-pressed', String(textPaneOpen));
}

/** Translates the galleries' item names after a locale change, once the SmartArt UI has loaded. */
export function localizeSmartArtGalleries(root: HTMLElement): void {
	loadedSmartArtKit()?.syncSmartArtFormatGalleries(root);
}
