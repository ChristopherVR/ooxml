import type { ToolbarActionId } from 'ooxml-ui/pptx';
import {
	EMPTY_RESOLVED_CUSTOMIZATION,
	isDialogAvailable,
	isPanelVisible,
	READ_ONLY_BADGE_ATTR,
	resolveReadOnlyBadge,
} from 'ooxml-ui/pptx';

import type { Translator } from '../../i18n';
import { createEl } from '../../render';
import { makeButton } from '../controls';
import { createIcon } from '../icons';
import {
	buildOverflowMenuItems,
	buildPresentMenuItems,
	makePrimaryMenu,
} from './ribbon-primary-menus';
import type { RibbonEditState, RibbonHandlers } from './ribbon-types';

export interface RibbonPrimaryRow {
	el: HTMLElement;
	setEditState(state: RibbonEditState): void;
	setAutosaveStatus(label: string, kind: 'idle' | 'saving' | 'saved' | 'error'): void;
	/** Reflect the inspector panel's open state on its toggle button. */
	setInspectorOpen(open: boolean): void;
	/** Whether the open deck carries VBA; the overflow menu offers Save as .pptm only then. */
	setHasMacros(hasMacros: boolean): void;
}

/**
 * Desktop quick-access row above the ribbon tabs, mirroring React's
 * `ToolbarPrimaryRow` right cluster: the "Present" split button with its
 * options dropdown, "+ Show", the inspector toggle, the settings gear, and the
 * "..." overflow menu. Save/undo/redo and autosave state live in the title
 * bar, matching React; Comments and Share sit on the tab row
 * (`ribbon-tab-bar.ts`). Collaboration appends its status pill (and, without
 * a tab row, its Share trigger) into this `.pptxv-ribbon-primary` row (see
 * `collab/collab-ui.ts`).
 */
export function createRibbonPrimaryRow(
	doc: Document,
	t: Translator,
	handlers: RibbonHandlers,
	hiddenActions?: readonly ToolbarActionId[],
	showInspector = true,
): RibbonPrimaryRow {
	const el = createEl(doc, 'div', 'pptxv-ribbon-primary');
	el.dataset.pptxChrome = 'ribbon-primary';
	const customization = handlers.nav.getCustomization?.() ?? EMPTY_RESOLVED_CUSTOMIZATION;
	const isShown = isPanelVisible(customization, 'primaryToolbar');
	el.hidden = !isShown;

	// -- Present split button + options dropdown -----------------------------
	const presentSplit = createEl(doc, 'div', 'pptxv-present-split');
	const presentMain = createEl(doc, 'button', 'pptxv-present-main');
	presentMain.type = 'button';
	presentMain.title = t('pptx.present.presentTooltip');
	presentMain.textContent = t('pptx.toolbar.present');
	presentMain.addEventListener('click', () => handlers.slideShow.startFromCurrent());
	const presentCaret = createEl(doc, 'button', 'pptxv-present-caret');
	presentCaret.type = 'button';
	presentCaret.title = t('pptx.present.optionsTooltip');
	presentCaret.setAttribute('aria-label', t('pptx.present.optionsTooltip'));
	presentCaret.setAttribute('aria-haspopup', 'menu');
	presentCaret.appendChild(createIcon(doc, 'chevron-down'));
	const presentMenu = makePrimaryMenu(
		doc,
		t('pptx.present.optionsTooltip'),
		buildPresentMenuItems(t, handlers, hiddenActions),
		(open) => {
			presentCaret.classList.toggle('is-active', open);
			presentCaret.setAttribute('aria-expanded', String(open));
		},
	);
	presentCaret.addEventListener('click', (event) => {
		event.stopPropagation();
		presentMenu.toggle();
	});
	presentSplit.append(presentMain, presentCaret, presentMenu.el);
	el.appendChild(presentSplit);

	// -- "+ Show" custom-shows quick action ----------------------------------
	const showBtn = createEl(doc, 'button', 'pptxv-show-btn');
	showBtn.type = 'button';
	showBtn.title = t('pptx.customShows.createTooltip');
	showBtn.textContent = t('pptx.customShows.addShow');
	showBtn.addEventListener('click', () => handlers.slideShow.openCustomShows());
	el.appendChild(showBtn);

	const separator = createEl(doc, 'span', 'pptxv-primary-sep');
	el.appendChild(separator);

	// -- Inspector toggle ----------------------------------------------------
	const inspectorToggle = showInspector
		? makeButton(doc, {
				label: t('pptx.toolbar.toggleInspector'),
				icon: 'panel-right',
				onClick: () => handlers.nav.toggleInspector?.(),
			})
		: null;
	if (inspectorToggle) {
		el.appendChild(inspectorToggle.btn);
	}

	const setAuthoringVisibility = (editable: boolean): void => {
		showBtn.hidden = !editable;
		showBtn.disabled = !editable;
		separator.hidden = !editable;
		if (inspectorToggle) {
			inspectorToggle.btn.hidden = !editable;
			inspectorToggle.setDisabled(!editable);
		}
	};
	setAuthoringVisibility(false);

	// -- Settings gear -------------------------------------------------------
	const settings = makeButton(doc, {
		label: t('pptx.toolbar.settingsShortcuts'),
		icon: 'settings',
		onClick: () => handlers.nav.openSettings(),
	});
	if (isDialogAvailable(customization, 'options')) {
		el.appendChild(settings.btn);
	}

	// -- Read-only badge (shared decision; shown while the deck cannot be edited) --
	const badgeView = resolveReadOnlyBadge({ editable: true });
	const readOnlyBadge = createEl(doc, 'span', 'pptxv-read-only-badge');
	readOnlyBadge.setAttribute(READ_ONLY_BADGE_ATTR, '');
	readOnlyBadge.setAttribute('role', badgeView.role);
	readOnlyBadge.textContent = t(badgeView.textKey);
	readOnlyBadge.hidden = true;
	el.appendChild(readOnlyBadge);

	// -- "..." overflow menu -------------------------------------------------
	const overflowHost = createEl(doc, 'div', 'pptxv-primary-menu-host');
	// Built for a read-only deck until `setEditState` says otherwise, like the authoring buttons.
	let overflowEditable = false;
	let overflowHasMacros = false;
	const overflowItems = (): ReturnType<typeof buildOverflowMenuItems> =>
		buildOverflowMenuItems(t, handlers, hiddenActions, overflowEditable, overflowHasMacros);
	const overflowMenu = makePrimaryMenu(doc, t('pptx.ribbon.moreActions'), overflowItems());
	const overflow = makeButton(doc, {
		label: t('pptx.ribbon.moreActions'),
		icon: 'ellipsis',
		onClick: () => overflowMenu.toggle(),
	});
	overflow.btn.setAttribute('aria-haspopup', 'menu');
	overflow.btn.addEventListener('pointerdown', (event) => event.stopPropagation());
	overflowHost.append(overflow.btn, overflowMenu.el);
	el.appendChild(overflowHost);

	return {
		el,
		setEditState({ editable }) {
			setAuthoringVisibility(editable);
			if (editable !== overflowEditable) {
				overflowEditable = editable;
				overflowMenu.setItems(overflowItems());
			}
			readOnlyBadge.hidden = !resolveReadOnlyBadge({ editable }).visible;
			// Shown once the document is known, read-only too: Present and Share live here.
			el.hidden = !isShown;
			if (!editable) {
				presentMenu.close();
				overflowMenu.close();
			}
		},
		setAutosaveStatus() {},
		setInspectorOpen(open) {
			inspectorToggle?.setActive(open);
		},
		setHasMacros(hasMacros) {
			if (hasMacros !== overflowHasMacros) {
				overflowHasMacros = hasMacros;
				overflowMenu.setItems(overflowItems());
			}
		},
	};
}
