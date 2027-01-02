import type { PptxUiSelectElement } from 'ooxml-ui/pptx';
import {
	createRibbonControlIcon,
	EMPTY_RIBBON_TRANSITION_DRAFT,
	resolveCustomization,
	ribbonTab,
	ribbonTabButtons,
} from 'ooxml-ui/pptx';
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import type { EditActions } from '../../editor/editor-edit-ops';
import type { FindReplaceActions } from '../../editor/editor-find-replace-actions';
import { readTextFormatState } from '../../editor/editor-format-mutations';
import { createTranslator } from '../../i18n';
import { createFontGroup } from './home/font-group';
import type { FontGroupHandlers } from './home/font-group';
import { createRibbon } from './ribbon';
import { buildOverflowMenuItems } from './ribbon-primary-menus';
import { createRibbonPrimaryRow } from './ribbon-primary-row';
import type { RibbonHandlers, RibbonInsertHandlers } from './ribbon-types';

/** A fake action bag: every method access returns a fresh `vi.fn()`, memoised. */
function fakeActions<T extends object>(): T {
	const cache = new Map<string, ReturnType<typeof vi.fn>>();
	return new Proxy({} as T, {
		get(_target, prop) {
			if (typeof prop !== 'string') {
				return undefined;
			}
			// Optional data hosts, not commands: a stub function would read as one of them.
			if (prop === 'reviewComments' || prop === 'commentRead') {
				return undefined;
			}
			let fn = cache.get(prop);
			if (!fn) {
				fn = vi.fn();
				cache.set(prop, fn);
			}
			return fn;
		},
	});
}

function buildHandlers(): RibbonHandlers {
	return {
		nav: {
			prev: vi.fn(),
			next: vi.fn(),
			zoomIn: vi.fn(),
			zoomOut: vi.fn(),
			zoomToFit: vi.fn(),
			togglePresentation: vi.fn(),
			normalView: vi.fn(),
			toggleNotes: vi.fn(),
			openAccessibility: vi.fn(),
			openSettings: vi.fn(),
			openHeaderFooter: vi.fn(),
			openCompare: vi.fn(),
			openSelectionPane: vi.fn(),
			openSlideSorter: vi.fn(),
			openReadingView: vi.fn(),
			openOutlineView: vi.fn(),
			openNotesPage: vi.fn(),
			openComments: vi.fn(),
			openHyperlink: vi.fn(),
			toggleInspector: vi.fn(),
			clearSelection: vi.fn(),
			toggleViewOption: vi.fn(),
			addGuide: vi.fn(),
			activateEyedropper: vi.fn(),
			toggleSpellCheck: vi.fn(),
		},
		primary: { undo: vi.fn(), redo: vi.fn(), save: vi.fn() },
		file: {
			openFile: vi.fn(),
			openRecentFile: vi.fn(),
			createPresentation: vi.fn(),
			openSettings: vi.fn(),
			openShare: vi.fn(),
			openDocumentProperties: vi.fn(),
			openFontEmbedding: vi.fn(),
			openDigitalSignatures: vi.fn(),
			openPasswordProtection: vi.fn(),
			openVersionHistory: vi.fn(),
			getRecentPresentationsCount: vi.fn(() => 50),
			save: vi.fn(),
			saveAsPpsx: vi.fn(),
			saveAsPptm: vi.fn(),
			saveAsPpt: vi.fn(),
			exportPng: vi.fn(),
			copySlideAsImage: vi.fn(),
			exportPdf: vi.fn(),
			exportGif: vi.fn(),
			exportVideo: vi.fn(),
			exportJson: vi.fn(),
			print: vi.fn(),
		},
		slideShow: {
			startFromBeginning: vi.fn(),
			startFromCurrent: vi.fn(),
			openPresenterView: vi.fn(),
			openBroadcast: vi.fn(),
			openSetUp: vi.fn(),
			startRehearsal: vi.fn(),
			rehearseWithCoach: vi.fn(),
			openCustomShows: vi.fn(),
			toggleSubtitles: vi.fn(),
			openSubtitleSettings: vi.fn(),
			toggleHideSlide: vi.fn(),
			showOptions: () => ({}),
			updateShowOptions: vi.fn(),
		},
		insert: fakeActions<RibbonInsertHandlers>(),
		edit: fakeActions<EditActions>(),
		findReplace: fakeActions<FindReplaceActions>(),
		design: { applyPresentationTheme: vi.fn(), applyThemeEdit: vi.fn() },
		transitions: {
			readDraft: () => ({ ...EMPTY_RIBBON_TRANSITION_DRAFT }),
			applyDraft: vi.fn(),
			readTransition: () => undefined,
			applyChange: vi.fn(),
		},
		draw: { setTool: vi.fn(), setColor: vi.fn(), setWidth: vi.fn() },
	};
}

describe('createRibbon', () => {
	it('uses canonical artwork for the Home commands and keeps action clusters joined', () => {
		const ribbon = createRibbon(document, createTranslator(), buildHandlers());
		for (const control of [
			'clipboard.formatPainter',
			'drawing.shapes',
			'drawing.arrange',
			'drawing.quickStyles',
			'drawing.shapeEffects',
		]) {
			const host = ribbon.el.querySelector(`[data-ribbon-control="home.${control}"]`)!;
			expect(host.querySelector('svg')?.innerHTML).toBe(
				createRibbonControlIcon(document, `home.${control}`).innerHTML,
			);
		}
		const indent = ribbon.el.querySelector(
			'[data-ribbon-control="home.paragraph.decreaseIndent"]',
		)!;
		expect(indent.parentElement?.dataset.pptxChrome).toBe('control-cluster');
		expect(indent.nextElementSibling?.getAttribute('data-ribbon-control')).toBe(
			'home.paragraph.increaseIndent',
		);
	});

	it('uses host translations for the custom-show quick action without changing its callback', () => {
		const messages = {
			'pptx.customShows.addShow': '+ 自定义放映',
			'pptx.customShows.createTooltip': '创建自定义放映',
		};
		const t = createTranslator('zh-CN', { 'zh-CN': messages });
		const handlers = buildHandlers();
		const row = createRibbonPrimaryRow(document, t, handlers);
		row.setEditState({ editable: true, canUndo: false, canRedo: false });
		const button = row.el.querySelector<HTMLButtonElement>('.pptxv-show-btn')!;
		expect(button.textContent).toBe(messages['pptx.customShows.addShow']);
		expect(button.title).toBe(messages['pptx.customShows.createTooltip']);
		button.click();
		expect(handlers.slideShow.openCustomShows).toHaveBeenCalledOnce();
	});

	it('shows the Read-only badge while the deck cannot be edited and clears it after', () => {
		const row = createRibbonPrimaryRow(document, createTranslator(), buildHandlers());
		const badge = row.el.querySelector<HTMLElement>('[data-pptx-read-only-badge]')!;
		expect(badge.textContent).toBe('Read-only');
		expect(badge.getAttribute('role')).toBe('status');
		row.setEditState({ editable: false, canUndo: false, canRedo: false });
		expect(badge.hidden).toBe(false);
		row.setEditState({ editable: true, canUndo: false, canRedo: false });
		expect(badge.hidden).toBe(true);
	});

	it('builds in a window short enough to collapse the ribbon', () => {
		// Every media query matches, so the auto-collapse query fires while the ribbon is built.
		vi.stubGlobal('matchMedia', (media: string) => ({
			matches: true,
			media,
			addEventListener: vi.fn(),
			removeEventListener: vi.fn(),
		}));
		try {
			const ribbon = createRibbon(document, createTranslator(), buildHandlers());
			expect(ribbon.el.querySelectorAll('.pptxv-ribbon-tab-content').length).toBeGreaterThan(0);
		} finally {
			vi.unstubAllGlobals();
		}
	});

	it('defaults to the Home tab visible, others hidden', () => {
		const t = createTranslator();
		const ribbon = createRibbon(document, t, buildHandlers());
		const panes = ribbon.el.querySelectorAll<HTMLElement>('.pptxv-ribbon-tab-content');
		const visible = Array.from(panes).filter((p) => !p.hidden);
		expect(visible).toHaveLength(1);
	});

	it('switches the visible tab pane when a tab button is clicked', () => {
		const t = createTranslator();
		const ribbon = createRibbon(document, t, buildHandlers());
		const tabs = ribbonTabButtons(ribbon.el);
		// [file, home, insert, draw, design, transitions, animations, slide show, view]
		tabs[2].click();
		const panes = ribbon.el.querySelectorAll<HTMLElement>('.pptxv-ribbon-tab-content');
		const visible = Array.from(panes).filter((p) => !p.hidden);
		expect(visible).toHaveLength(1);
		expect(visible[0].querySelector('pptx-ui-ribbon-insert')).toBeTruthy();
	});

	it('dispatches the supported Slide Show actions', () => {
		const t = createTranslator();
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, t, handlers);
		const tabs = ribbonTabButtons(ribbon.el);
		tabs[7].click();
		const command = (id: string) =>
			ribbon.el
				.querySelector(`[data-ribbon-control="${id}"]`)!
				.shadowRoot!.querySelector('pptx-ui-ribbon-command')
				?.shadowRoot?.querySelector('button') ??
			ribbon.el
				.querySelector(`[data-ribbon-control="${id}"]`)!
				.shadowRoot!.querySelector('button')!;
		command('slideShow.startSlideShow.fromBeginning').click();
		const subtitles = ribbon.el.querySelector(
			'[data-ribbon-control="slideShow.captions.subtitles"]',
		)!;
		subtitles.shadowRoot!.querySelector('label')!.click();
		command('slideShow.captions.subtitleSettings').click();
		command('slideShow.startSlideShow.fromCurrent').click();
		command('slideShow.present.broadcast').click();
		expect(handlers.slideShow.startFromBeginning).toHaveBeenCalledOnce();
		expect(handlers.slideShow.startFromCurrent).toHaveBeenCalledOnce();
		expect(handlers.slideShow.openBroadcast).toHaveBeenCalledOnce();
		expect(handlers.slideShow.toggleSubtitles).toHaveBeenCalledOnce();
		expect(
			ribbon.el.querySelector('pptx-ui-subtitle-settings')!.shadowRoot!.querySelector('dialog')!
				.open,
		).toBeTruthy();
		ribbon.setSubtitlesVisible(true);
		expect(subtitles.hasAttribute('checked')).toBeTruthy();
	});

	it('opens language settings and starts recording from either record command', () => {
		const t = createTranslator();
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, t, handlers);
		const tabs = ribbonTabButtons(ribbon.el);
		tabs[8].click();
		const recordButtons = Array.from(
			ribbon.el.querySelectorAll('.pptxv-ribbon-tab-content:not([hidden]) pptx-ui-ribbon-command'),
		).map((host) => host.shadowRoot!.querySelector<HTMLButtonElement>('button')!);
		// Camera / Manage / Help are disabled placeholders, as in React; only the
		// two Record commands do anything.
		const byLabel = (label: string) =>
			recordButtons.find(
				(button) => (button.getAttribute('aria-label') ?? button.textContent?.trim()) === label,
			);
		expect(byLabel('Cameo')?.disabled).toBeTruthy();
		expect(byLabel('Learn More')?.disabled).toBeTruthy();
		byLabel(t('pptx.slideShow.fromBeginning'))?.click();
		byLabel(t('pptx.slideShow.fromCurrent'))?.click();
		expect(handlers.slideShow.startRehearsal).toHaveBeenCalledTimes(2);

		tabs[9].click();
		ribbon.el
			.querySelector('[data-ribbon-control="review.language.language"]')!
			.shadowRoot!.querySelector<HTMLButtonElement>('button')!
			.click();
		expect(handlers.nav.openSettings).toHaveBeenCalledWith('general');
	});

	it('routes Design > Slide Size to the inspector card, not Document Properties', () => {
		const t = createTranslator();
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, t, handlers);
		const slideSize = ribbon.el
			.querySelector('[data-ribbon-control="design.customize.slideSize"]')!
			.shadowRoot!.querySelector<HTMLButtonElement>('button')!;
		slideSize.click();
		// The only slide-size control is the inspector deck panel's SLIDE SIZE
		// card, and that panel only renders with nothing selected.
		expect(handlers.nav.clearSelection).toHaveBeenCalledOnce();
		expect(handlers.nav.toggleInspector).toHaveBeenCalledOnce();
		expect(handlers.file.openDocumentProperties).not.toHaveBeenCalled();

		// Already open: opening it again would close it.
		ribbon.setInspectorOpen(true);
		slideSize.click();
		expect(handlers.nav.toggleInspector).toHaveBeenCalledOnce();
	});

	it('setEditState keeps the primary row and tab bar when not editable, so File stays reachable', () => {
		const t = createTranslator();
		const ribbon = createRibbon(document, t, buildHandlers());
		ribbon.setEditState({ editable: false, canUndo: false, canRedo: false });
		expect(ribbon.el.querySelector<HTMLElement>('.pptxv-ribbon-primary')?.hidden).toBeFalsy();
		expect(ribbon.el.querySelector<HTMLElement>('pptx-ui-ribbon-tabs')?.hidden).toBeFalsy();

		ribbon.setEditState({ editable: true, canUndo: true, canRedo: false });
		expect(ribbon.el.querySelector<HTMLElement>('.pptxv-ribbon-primary')?.hidden).toBeFalsy();
		expect(ribbon.el.querySelector<HTMLElement>('pptx-ui-ribbon-tabs')?.hidden).toBeFalsy();
	});

	it('does not duplicate status-bar navigation above the ribbon tabs', () => {
		const t = createTranslator();
		const ribbon = createRibbon(document, t, buildHandlers());
		ribbon.update({ current: 1, total: 5, zoomPercent: 150 });
		expect(ribbon.el.querySelector('.pptxv-ribbon-nav')).toBeNull();
		expect(ribbon.el.querySelector('.pptxv-counter')).toBeNull();
	});

	it('opens the PowerPoint-style backstage with save and export pages', () => {
		const t = createTranslator();
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, t, handlers);
		ribbon.setEditState({ editable: true, canUndo: false, canRedo: false });
		const fileTab = Array.from(ribbonTabButtons(ribbon.el)).find(
			(button) => button.textContent === 'File',
		);
		fileTab?.click();
		const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage');
		expect(backstage?.hidden).toBeFalsy();
		expect(backstage?.textContent).toContain('Blank Presentation');
		expect(backstage?.textContent).toContain('Recent');
		expect(backstage?.textContent).toContain('Save As');
		expect(backstage?.textContent).toContain('Export');
		const navButtons = backstage?.querySelectorAll('nav button') ?? [];
		expect(backstage?.querySelectorAll('nav button svg')).toHaveLength(navButtons.length);
		const infoButton = Array.from(navButtons).find(
			(button) => button.textContent?.trim() === 'Info',
		);
		infoButton?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
		expect(backstage?.querySelectorAll('.pptxv-bs-actions svg')).toHaveLength(5);
	});

	it('drops the Info cards that change the file on a read-only deck', () => {
		const t = createTranslator();
		const cards = (customization: ViewerCustomization, editable: boolean): string[] => {
			document.body.replaceChildren();
			const handlers = buildHandlers();
			handlers.file.getCustomization = () => resolveCustomization(customization);
			const ribbon = createRibbon(document, t, handlers);
			ribbon.setEditState({ editable, canUndo: false, canRedo: false });
			Array.from(ribbonTabButtons(ribbon.el))
				.find((button) => button.textContent === 'File')
				?.click();
			const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage');
			Array.from(backstage?.querySelectorAll<HTMLButtonElement>('nav button') ?? [])
				.find((button) => button.textContent?.trim() === 'Info')
				?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
			return Array.from(backstage?.querySelectorAll('.pptxv-bs-actions strong') ?? []).map(
				(node) => node.textContent ?? '',
			);
		};
		const readOnly = [
			t('pptx.backstage.card.inspect.title'),
			t('pptx.backstage.card.signatures.title'),
		];
		expect(cards({}, true)).toContain(t('pptx.backstage.card.protect.title'));
		expect(cards({}, false)).toStrictEqual(readOnly);
		expect(cards({ capabilities: { edit: false } }, true)).toStrictEqual(readOnly);
	});

	it('returns to the default tab when a presentation has loaded', () => {
		const ribbon = createRibbon(document, createTranslator(), buildHandlers());
		Array.from(ribbonTabButtons(ribbon.el))
			.find((button) => button.textContent === 'File')
			?.click();
		expect(ribbon.el.querySelector<HTMLElement>('.pptxv-backstage')?.hidden).toBeFalsy();

		ribbon.showDefaultTab();
		expect(ribbon.el.querySelector<HTMLElement>('.pptxv-backstage')?.hidden).toBeTruthy();
		expect(ribbon.el.querySelector<HTMLElement>('.pptxv-ribbon-home-content')?.hidden).toBeFalsy();
	});

	it('keeps the backstage on the viewer host and returns to File on Escape', async () => {
		const outside = document.createElement('button');
		const host = document.createElement('div');
		host.setAttribute('data-pptx-theme-root', '');
		document.body.append(outside, host);
		vi.spyOn(host, 'getBoundingClientRect').mockReturnValue({
			left: 160,
			top: 40,
			width: 1000,
			height: 700,
		} as DOMRect);
		const ribbon = createRibbon(document, createTranslator(), buildHandlers());
		host.append(ribbon.el);
		const fileTab = Array.from(ribbonTabButtons(ribbon.el)).find(
			(button) => button.textContent === 'File',
		)!;
		fileTab.focus();
		fileTab.click();
		await Promise.resolve();
		const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage')!;
		expect([
			backstage.style.left,
			backstage.style.top,
			backstage.style.width,
			backstage.style.height,
		]).toStrictEqual(['160px', '40px', '1000px', '700px']);
		const escape = (target: Element) =>
			target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		escape(outside);
		expect(backstage.hidden).toBeFalsy();
		escape(backstage.querySelector('button')!);
		expect(backstage.hidden).toBeTruthy();
		const root = fileTab.getRootNode() as Document | ShadowRoot;
		expect(root.activeElement).toBe(fileTab);
		host.remove();
		outside.remove();
		vi.restoreAllMocks();
	});

	it('offers a PowerPoint 97-2003 (.ppt) card on the Save As page', () => {
		const t = createTranslator();
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, t, handlers);
		Array.from(ribbonTabButtons(ribbon.el))
			.find((button) => button.textContent === 'File')
			?.click();
		const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage');
		Array.from(backstage?.querySelectorAll<HTMLButtonElement>('nav button') ?? [])
			.find((button) => button.textContent?.trim() === 'Save As')
			?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
		const cards = Array.from(
			backstage?.querySelectorAll<HTMLButtonElement>('.pptxv-bs-actions button') ?? [],
		);
		const pptCard = cards.find((button) =>
			button.textContent?.includes(t('pptx.backstage.card.saveAsPpt.title')),
		);
		expect(pptCard).toBeTruthy();
		expect(pptCard?.querySelector('svg')).toBeTruthy();
		// The .ppt card sits after the macro-enabled card, which is hidden until
		// the deck has macros, so the order is pptx, ppsx, ppt.
		expect(cards.indexOf(pptCard as HTMLButtonElement)).toBe(2);
		pptCard?.click();
		expect(handlers.file.saveAsPpt).toHaveBeenCalledOnce();
		expect(handlers.file.saveAsPptm).not.toHaveBeenCalled();
		expect(handlers.file.save).not.toHaveBeenCalled();
	});

	it('lists Save as .ppt in the overflow menu right after the macro-enabled entry', () => {
		const t = createTranslator();
		const handlers = buildHandlers();
		const items = buildOverflowMenuItems(t, handlers, undefined, true, true);
		const labels = items.map((item) => item.label);
		const pptIndex = labels.indexOf(t('pptx.file.saveAsPptTooltip'));
		expect(pptIndex).toBe(labels.indexOf(t('pptx.file.saveAsPptmTooltip')) + 1);
		items[pptIndex].run();
		expect(handlers.file.saveAsPpt).toHaveBeenCalledOnce();
		expect(buildOverflowMenuItems(t, handlers, ['export']).map((item) => item.label)).not.toContain(
			t('pptx.file.saveAsPptTooltip'),
		);
	});

	it('offers Save as .pptm in the overflow menu only for a deck with macros', () => {
		const t = createTranslator();
		const row = createRibbonPrimaryRow(document, t, buildHandlers());
		row.setEditState({ editable: true, canUndo: false, canRedo: false });
		const menuLabels = (): string[] =>
			Array.from(row.el.querySelectorAll('.pptxv-primary-menu-item')).map(
				(item) => item.textContent ?? '',
			);
		expect(menuLabels()).not.toContain(t('pptx.file.saveAsPptmTooltip'));
		expect(menuLabels()).toContain(t('pptx.file.saveAsPptTooltip'));
		row.setHasMacros(true);
		expect(menuLabels()).toContain(t('pptx.file.saveAsPptmTooltip'));
	});

	describe('overflow menu gates (#1134, #1135)', () => {
		const t = createTranslator();
		const withCustomization = (customization: ViewerCustomization): RibbonHandlers => {
			const handlers = buildHandlers();
			handlers.file.getCustomization = () => resolveCustomization(customization);
			return handlers;
		};
		const labels = (handlers: RibbonHandlers, canEdit = true): string[] =>
			buildOverflowMenuItems(t, handlers, undefined, canEdit).map((item) => item.label);
		const editing = [
			t('pptx.security.protectPresentation'),
			t('pptx.ribbon.embedFonts'),
			t('pptx.ribbon.versionHistory'),
		];

		it('leaves out the commands that change the file on a read-only deck', () => {
			const editable = labels(buildHandlers());
			expect(editable).toStrictEqual(expect.arrayContaining(editing));
			for (const readOnly of [
				labels(buildHandlers(), false),
				labels(withCustomization({ capabilities: { edit: false } })),
			]) {
				for (const label of editing) {
					expect(readOnly).not.toContain(label);
				}
				expect(readOnly).toContain(t('pptx.ribbon.documentProperties'));
				expect(readOnly).toContain(t('pptx.viewer.digitalSignatures'));
			}
		});

		it('drops an entry whose dialog the host hid', () => {
			const items = labels(
				withCustomization({ hiddenDialogs: ['passwordProtection', 'signatures'] }),
			);
			expect(items).not.toContain(t('pptx.security.protectPresentation'));
			expect(items).not.toContain(t('pptx.viewer.digitalSignatures'));
			expect(items).toContain(t('pptx.ribbon.embedFonts'));
		});

		it('drops Copy Slide as Image when copying is off', () => {
			expect(labels(buildHandlers())).toContain(t('pptx.file.copyImageTooltip'));
			expect(labels(withCustomization({ capabilities: { copy: false } }))).not.toContain(
				t('pptx.file.copyImageTooltip'),
			);
		});

		it('rebuilds the overflow menu when the deck turns editable', () => {
			const row = createRibbonPrimaryRow(document, t, buildHandlers());
			const menuLabels = (): string[] =>
				Array.from(row.el.querySelectorAll('.pptxv-primary-menu-item')).map(
					(item) => item.textContent ?? '',
				);
			row.setEditState({ editable: false, canUndo: false, canRedo: false });
			expect(menuLabels()).not.toContain(t('pptx.ribbon.embedFonts'));
			row.setEditState({ editable: true, canUndo: false, canRedo: false });
			expect(menuLabels()).toContain(t('pptx.ribbon.embedFonts'));
			// A read-only deck never starts its menu with, or doubles, a separator.
			row.setEditState({ editable: false, canUndo: false, canRedo: false });
			const menu = row.el.querySelectorAll('.pptxv-primary-menu')[1]!;
			const kinds = Array.from(menu.children).map((child) =>
				child.classList.contains('pptxv-primary-menu-sep') ? 'sep' : 'item',
			);
			expect(kinds[0]).toBe('item');
			expect(kinds.join(',')).not.toContain('sep,sep');
		});
	});

	it('opens viewer settings immediately from File Options', () => {
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, createTranslator(), handlers);
		Array.from(ribbonTabButtons(ribbon.el))
			.find((button) => button.textContent === 'File')
			?.click();
		const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage');
		Array.from(backstage?.querySelectorAll<HTMLButtonElement>('nav button') ?? [])
			.find((button) => button.textContent?.trim() === 'Options')
			?.click();
		expect(handlers.file.openSettings).toHaveBeenCalledOnce();
	});

	it('opens the collaboration workflow from Share with People', () => {
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, createTranslator(), handlers);
		Array.from(ribbonTabButtons(ribbon.el))
			.find((button) => button.textContent === 'File')
			?.click();
		const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage');
		Array.from(backstage?.querySelectorAll<HTMLButtonElement>('nav button') ?? [])
			.find((button) => button.textContent?.trim() === 'Share')
			?.click();
		Array.from(backstage?.querySelectorAll<HTMLButtonElement>('main button') ?? [])
			.find((button) => button.textContent?.includes('Share with People'))
			?.click();
		expect(handlers.file.openShare).toHaveBeenCalledOnce();
	});

	it('disables editing-only Review and View commands in read-only mode', () => {
		const t = createTranslator();
		const ribbon = createRibbon(document, t, buildHandlers());
		ribbon.setEditable(false);
		const button = (label: string) =>
			ribbon.el.querySelector<HTMLButtonElement>(`button[aria-label="${label}"]`) ??
			Array.from(ribbon.el.querySelectorAll(`pptx-ui-ribbon-command[label="${label}"]`)).map(
				(host) => host.shadowRoot!.querySelector<HTMLButtonElement>('button')!,
			)[0];
		expect(button(t('pptx.ribbon.compare'))?.disabled).toBeTruthy();
		expect(button(t('pptx.master.title'))?.disabled).toBeTruthy();
		expect(button(t('pptx.ribbon.templatesOff'))?.disabled).toBeTruthy();
		expect(button(t('pptx.ribbon.eyedropper'))?.disabled).toBeTruthy();

		ribbon.setEditable(true);
		expect(button(t('pptx.ribbon.compare'))?.disabled).toBeFalsy();
		expect(button(t('pptx.master.title'))?.disabled).toBeFalsy();
		expect(button(t('pptx.ribbon.templatesOff'))?.disabled).toBeFalsy();
		expect(button(t('pptx.ribbon.eyedropper'))?.disabled).toBeFalsy();
	});

	describe('hiddenActions', () => {
		it('omitting hiddenActions renders every tab (backward compatible default)', () => {
			const t = createTranslator();
			const ribbon = createRibbon(document, t, buildHandlers());
			const tabs = ribbonTabButtons(ribbon.el);
			expect(tabs).toHaveLength(12);
		});

		it('never constructs a hidden ribbon tab: no tab button and no pane content', () => {
			const t = createTranslator();
			const ribbon = createRibbon(document, t, buildHandlers(), ['insert']);
			const tabLabels = Array.from(ribbonTabButtons(ribbon.el)).map((btn) => btn.textContent);
			expect(tabLabels).not.toContain(t('pptx.ribbon.tab.insert'));
			expect(ribbon.el.querySelector('pptx-ui-ribbon-insert')).toBeNull();
		});

		it('falls back to the first visible tab (File) when the default (Home) tab is hidden', () => {
			const t = createTranslator();
			const ribbon = createRibbon(document, t, buildHandlers(), ['home']);
			// File's pane (`.pptxv-backstage`) isn't a `.pptxv-ribbon-tab-content`
			// pane like the others, so check it directly plus every other pane.
			expect(ribbon.el.querySelector<HTMLElement>('.pptxv-backstage')?.hidden).toBeFalsy();
			const otherPanes = ribbon.el.querySelectorAll<HTMLElement>('.pptxv-ribbon-tab-content');
			expect(Array.from(otherPanes).every((pane) => pane.hidden)).toBeTruthy();
		});

		it('hides the Broadcast action from the Slide Show tab', () => {
			const t = createTranslator();
			const ribbon = createRibbon(document, t, buildHandlers(), ['broadcast']);
			const tabs = ribbonTabButtons(ribbon.el);
			tabs[7].click();
			expect(ribbon.el.querySelector(`[aria-label="${t('pptx.slideShow.broadcast')}"]`)).toBeNull();
		});

		it('hides the Export actions grid in the File tab', () => {
			const t = createTranslator();
			const ribbon = createRibbon(document, t, buildHandlers(), ['export']);
			const fileTab = Array.from(ribbonTabButtons(ribbon.el)).find(
				(button) => button.textContent === 'File',
			);
			fileTab?.click();
			const backstage = ribbon.el.querySelector<HTMLElement>('.pptxv-backstage');
			const exportNav = Array.from(backstage?.querySelectorAll('nav button') ?? []).find(
				(button) => button.textContent?.trim() === 'Export',
			);
			exportNav?.dispatchEvent(new MouseEvent('click', { bubbles: true }));
			expect(backstage?.querySelectorAll('.pptxv-bs-actions button')).toHaveLength(0);
		});

		it('hides the zoom commands from the View tab', () => {
			const t = createTranslator();
			const ribbon = createRibbon(document, t, buildHandlers(), ['zoom']);
			const tabs = ribbonTabButtons(ribbon.el);
			const viewTabIndex = Array.from(tabs).findIndex(
				(button) => button.textContent === t('pptx.ribbon.tab.view'),
			);
			tabs[viewTabIndex].click();
			expect(ribbon.el.querySelector(`[data-ribbon-control="view.zoom.fitToWindow"]`)).toBeNull();
			expect(ribbon.el.querySelector(`[data-ribbon-control="view.zoom.zoom"]`)).toBeNull();
			// An unrelated View action stays, proving the hide is scoped to that id.
			expect(
				ribbon.el.querySelector(`[data-ribbon-control="view.presentationViews.normal"]`),
			).not.toBeNull();
		});
	});
});

describe('host ribbon tabs', () => {
	const reports = (run: () => void, label = 'Reports') => ({
		id: 'reports',
		label,
		groups: [{ label: 'Export', commands: [{ id: 'export', label: 'Export', run }] }],
	});
	const tabOf = (ribbon: ReturnType<typeof createRibbon>, id: string) =>
		ribbonTab(ribbon.el, `[data-ribbon-add-in-tab="${id}"]`);

	it('adds a tab after Help, shows its commands and reports the one chosen', () => {
		const ribbon = createRibbon(document, createTranslator(), buildHandlers());
		document.body.append(ribbon.el);
		const first = vi.fn();
		const latest = vi.fn();
		const heard = vi.fn();
		ribbon.el.addEventListener('office-ribbon-add-in', (event) =>
			heard((event as CustomEvent).detail),
		);
		ribbon.setRibbonAddIns([reports(first), { ...reports(first), id: 'home', label: 'Fake' }]);
		const tabs = [...ribbonTabButtons(ribbon.el)];
		// After the fixed tabs; a host tab cannot take a built-in id.
		expect(tabs.at(-1)).toBe(tabOf(ribbon, 'reports'));
		expect(tabs.map((tab) => tab.textContent)).not.toContain('Fake');
		expect(tabOf(ribbon, 'reports')!.textContent).toBe('Reports');
		const body = ribbon.el.querySelector('pptx-ui-ribbon-add-in')!;
		const pane = body.parentElement!;
		expect(pane.hidden).toBeTruthy();
		tabOf(ribbon, 'reports')!.click();
		expect(pane.hidden).toBeFalsy();
		expect(tabOf(ribbon, 'reports')!.getAttribute('aria-selected')).toBe('true');
		// A new descriptor keeps the pane and the command element, and runs the new callback.
		const command = body.querySelector('pptx-ui-ribbon-command')!;
		ribbon.setRibbonAddIns([reports(latest, 'Reporting')]);
		expect(tabOf(ribbon, 'reports')!.textContent).toBe('Reporting');
		expect(body.querySelector('pptx-ui-ribbon-command')).toBe(command);
		command.shadowRoot!.querySelector('button')!.click();
		expect(first).not.toHaveBeenCalled();
		expect(latest).toHaveBeenCalledOnce();
		expect(heard).toHaveBeenCalledWith({ tab: 'reports', command: 'export' });
		ribbon.el.remove();
	});

	it('falls back to the default tab when the host removes the tab that is showing', () => {
		const ribbon = createRibbon(document, createTranslator(), buildHandlers());
		document.body.append(ribbon.el);
		ribbon.setRibbonAddIns([reports(vi.fn())]);
		tabOf(ribbon, 'reports')!.click();
		ribbon.setRibbonAddIns([]);
		expect(tabOf(ribbon, 'reports')).toBeNull();
		expect(ribbon.el.querySelector('pptx-ui-ribbon-add-in')).toBeNull();
		const selected = ribbonTab(ribbon.el, '[role="tab"][aria-selected="true"]')!;
		expect(selected.hasAttribute('data-ribbon-add-in-tab')).toBeFalsy();
		const shown = [
			...ribbon.el.querySelectorAll<HTMLElement>('[data-pptx-chrome="ribbon-content"]'),
		].filter((pane) => !pane.hidden);
		expect(shown).toHaveLength(1);
		ribbon.el.remove();
	});
});

describe('home font size', () => {
	it.each([
		['empty selection', false, true, true],
		['read-only selection', true, false, true],
		['editable selection', true, true, false],
	] as const)('gates font pickers for %s', (_name, canFormat, editable, disabled) => {
		const group = createFontGroup(document, createTranslator(), fakeActions<FontGroupHandlers>());
		group.update({ canFormat, editable, text: readTextFormatState(undefined) });
		for (const label of ['Font family', 'Font size']) {
			expect(group.el.querySelector<HTMLButtonElement>(`[aria-label="${label}"]`)?.disabled).toBe(
				disabled,
			);
		}
	});

	it('shows points and sends a point preset to the format action', () => {
		const t = createTranslator();
		const setFontSize = vi.fn();
		const group = createFontGroup(document, t, {
			toggleBold: vi.fn(),
			toggleItalic: vi.fn(),
			toggleUnderline: vi.fn(),
			toggleStrikethrough: vi.fn(),
			toggleTextShadow: vi.fn(),
			setFontFamily: vi.fn(),
			setFontSize,
			changeFontSize: vi.fn(),
			setTextColor: vi.fn(),
			setHighlightColor: vi.fn(),
			setCharacterSpacing: vi.fn(),
			changeCase: vi.fn(),
			clearFormatting: vi.fn(),
		});
		group.update({
			canFormat: true,
			editable: true,
			text: readTextFormatState({
				type: 'text',
				id: 'font-size',
				x: 0,
				y: 0,
				width: 100,
				height: 20,
				text: 'Hello',
				textStyle: { fontSize: 48.1 * (96 / 72) },
			}),
		});

		document.body.append(group.el);
		const dropdown = group.el.querySelector<PptxUiSelectElement>(
			'pptx-ui-select[data-font-picker="size"]',
		)!;
		expect(dropdown.shadowRoot!.querySelector('[part="value"]')?.textContent).toBe('48.1');
		dropdown.shadowRoot!.querySelector<HTMLButtonElement>('button')!.click();
		const index = dropdown.options.findIndex((option) => option.value === '10');
		dropdown.shadowRoot!.querySelector<HTMLElement>(`[data-index="${index}"]`)!.click();
		expect(setFontSize).toHaveBeenCalledExactlyOnceWith(10);
		group.el.remove();
	});
});

describe('an equation of the speaker notes', () => {
	it('opens the equation panel with it, which answers the notes and not the slide', () => {
		const handlers = buildHandlers();
		const ribbon = createRibbon(document, createTranslator(), handlers);
		const root = document.createElement('div');
		root.className = 'pptxv';
		root.append(ribbon.el);
		document.body.append(root);
		ribbon.attachNotesEquations(root);
		const apply = vi.fn(() => true);
		const closed = vi.fn();
		const ask = (omml?: Record<string, unknown>) =>
			root.appendChild(document.createElement('div')).dispatchEvent(
				new CustomEvent('pptx-notes-equation', {
					bubbles: true,
					detail: { omml, apply, closed },
				}),
			);
		const panel = root.querySelector<HTMLElement>('.pptxv-eqdlg-root')!;
		const input = panel.querySelector<HTMLTextAreaElement>('.pptxv-eqdlg-input')!;
		const submit = () => {
			input.dispatchEvent(new Event('input', { bubbles: true }));
			input.dispatchEvent(
				new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true }),
			);
		};

		ask({ 'm:oMath': { 'm:r': { 'm:t': 'x' } } });
		expect(panel.hidden).toBe(false);
		expect(input.value).toBe('x');
		input.value = 'y';
		submit();
		expect(apply).toHaveBeenCalledOnce();
		expect(panel.hidden).toBe(true);
		expect(handlers.insert.insertEquation).not.toHaveBeenCalled();

		// Closed without an answer, the next equation is for the slide.
		ask();
		expect(input.value).toBe('');
		panel.querySelector<HTMLButtonElement>('.pptxv-eqdlg-close')!.click();
		expect(closed).toHaveBeenCalledOnce();
		ribbon.toggleEquationPanel();
		input.value = 'z';
		submit();
		expect(apply).toHaveBeenCalledOnce();
		expect(handlers.insert.insertEquation).toHaveBeenCalledOnce();
		root.remove();
	});
});
