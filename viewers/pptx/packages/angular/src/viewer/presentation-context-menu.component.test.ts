/**
 * presentation-context-menu.component.test.ts: guards for the slide-show
 * right-click menu (Options > Advanced > "Show menu on right mouse click").
 *
 * The menu's items come from the rendered component; the overlay's side is static
 * markup/bindings, so those are source-text guards (`presentation-toolbar.component.test.ts`).
 */
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService } from '@ngx-translate/core';
import { getPresentationContextMenuSections } from 'ooxml-ui/pptx';
import type { ContextMenuViewState } from 'ooxml-ui/pptx';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';

import { componentSource } from './component-source.test-support';
import { PresentationContextMenuComponent } from './presentation-context-menu.component';
import { declareSignalFields } from './signal-inputs.test-support';

const here = dirname(fileURLToPath(import.meta.url));
const menuSource = componentSource(here, 'presentation-context-menu.component.ts');
const overlaySource = componentSource(here, 'presentation-overlay.component.ts');
const toolbarSource = componentSource(here, 'presentation-toolbar.component.ts');

beforeAll(() => {
	declareSignalFields(PresentationContextMenuComponent, here);
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
});
afterEach(() => TestBed.resetTestingModule());

/** The open menu: the ids of its items, and what picking one does. */
function open(inputs: Record<string, unknown> = {}) {
	TestBed.configureTestingModule({ providers: [provideTranslateService()] });
	const fixture = TestBed.createComponent(PresentationContextMenuComponent);
	for (const [name, value] of Object.entries({ x: 1, y: 2, ...inputs })) {
		fixture.componentRef.setInput(name, value);
	}
	const seen: string[] = [];
	fixture.componentInstance.action.subscribe((id) => seen.push(id));
	fixture.componentInstance.closed.subscribe(() => seen.push('closed'));
	fixture.detectChanges();
	const menu = (fixture.nativeElement as HTMLElement).querySelector('pptx-ui-context-menu')!;
	const { items } = (menu as unknown as { state: ContextMenuViewState }).state;
	const pick = (id: string) =>
		menu.dispatchEvent(new CustomEvent('menu-request', { detail: { id } }));
	return { ids: items.map(({ id }) => id), pick, seen };
}

describe('presentation-context-menu.component', () => {
	it('renders every action id the shared descriptor produces (all capabilities on)', () => {
		const { ids, pick, seen } = open({ autoAdvance: 'running' });
		const produced = getPresentationContextMenuSections({
			seeAllSlides: true,
			presenterView: true,
			pointerTools: true,
			eraseInk: true,
			blankBlack: true,
			blankWhite: true,
			autoAdvance: 'running',
		}).flatMap((section) => section.items.map(({ id }) => id));
		expect(produced).toContain('presenterView');
		expect(ids).toStrictEqual(produced);
		// Every chosen id reaches the same output, and the menu closes.
		for (const id of produced) {
			pick(id);
		}
		expect(seen).toStrictEqual(produced.flatMap((id) => [id, 'closed']));
	});

	it('leaves Presenter View out of a show that has none', () => {
		const all = open().ids;
		TestBed.resetTestingModule();
		const { ids } = open({ presenterViewAvailable: false });
		expect(ids).toStrictEqual(all.filter((id) => id !== 'presenterView'));
		expect(ids).not.toStrictEqual(all);
	});

	it('renders through the shared element, above the presentation overlay', () => {
		expect(menuSource).toContain('<pptx-ui-context-menu');
		expect(menuSource).toContain('(menu-close)="closed.emit()"');
		expect(menuSource).toContain('CONTEXT_MENU_PRESENTATION_LAYER');
		expect(menuSource).toContain(`markers: ['data-pptx-presentation-menu']`);
		expect(menuSource).toContain(`this.t('pptx.presentation.menuLabel')`);
		expect(menuSource).not.toContain('HostListener');
	});
});

describe('presentation-overlay right-click gating', () => {
	it('routes the stage contextmenu event through onStageContextMenu, not a bare preventDefault', () => {
		expect(overlaySource).toContain('(contextmenu)="onStageContextMenu($event)"');
	});

	it('swallows the click and never opens the menu when the option is off', () => {
		// An audience display (`showChrome.contextMenu` false) never opens it either (#1138).
		expect(overlaySource).toContain(
			'if (!this.showChrome.contextMenu || !this.showMenuOnRightClick())',
		);
	});

	it('renders the menu component gated by contextMenuState', () => {
		expect(overlaySource).toContain('pptx-presentation-context-menu');
		expect(overlaySource).toContain('@if (contextMenuState(); as pos)');
	});

	it('maps every shared action id onto a real handler', () => {
		const sections = getPresentationContextMenuSections({
			seeAllSlides: true,
			presenterView: true,
			pointerTools: true,
			eraseInk: true,
			blankBlack: true,
			blankWhite: true,
		});
		for (const section of sections) {
			for (const item of section.items) {
				expect(overlaySource, `onContextMenuAction is missing a case for "${item.id}"`).toContain(
					`case '${item.id}':`,
				);
			}
		}
	});
});

describe('presentation toolbar popup gating', () => {
	it('never auto-reveals on mousemove when popupToolbarEnabled is false', () => {
		expect(toolbarSource).toContain('if (!this.popupToolbarEnabled())');
	});

	it('the overlay threads Options > Advanced > "Show popup toolbar" into the toolbar', () => {
		expect(overlaySource).toContain('[popupToolbarEnabled]="showPopupToolbar()"');
	});
});
