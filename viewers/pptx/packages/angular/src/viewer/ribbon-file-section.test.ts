import { ElementRef, Injector, runInInjectionContext } from '@angular/core';
import { resolveCustomization } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import { RibbonFileSectionComponent, visibleMainNav } from './ribbon-file-section.component';

/** The protected template surface the backstage cards render from. */
interface FileSectionInternals {
	page: { set: (id: 'export' | 'saveAs') => void };
	actions: () => readonly { titleKey: string; icon: string; event: { emit: () => void } }[];
	run: (event: { emit: () => void }) => void;
}

function createFileSection(): RibbonFileSectionComponent {
	return runInInjectionContext(
		Injector.create({ providers: [] }),
		() => new RibbonFileSectionComponent(),
	);
}

describe('visibleMainNav', () => {
	it('includes the Export entry when hiddenActions is omitted (backward-compatible default)', () => {
		const ids = visibleMainNav(undefined).map((item) => item.id);
		expect(ids).toContain('export');
	});

	it('drops the Export entry when "export" is hidden, leaving unrelated entries', () => {
		const ids = visibleMainNav(['export']).map((item) => item.id);
		expect(ids).not.toContain('export');
		expect(ids).toContain('home');
		expect(ids).toContain('save');
	});

	it('leaves the Export entry when an unrelated action is hidden', () => {
		const ids = visibleMainNav(['share']).map((item) => item.id);
		expect(ids).toContain('export');
	});
});

describe('export page JSON card', () => {
	it('shows the Export as JSON card on the export page', () => {
		const file = createFileSection();
		const internals = file as unknown as FileSectionInternals;
		internals.page.set('export');

		const card = internals
			.actions()
			.find((action) => action.titleKey === 'pptx.backstage.card.json.title');
		expect(card).toBeDefined();
		expect(card?.icon).toBe('{}');
	});

	it('fires exportJson (and closes the backstage) when the card is clicked', () => {
		const file = createFileSection();
		const internals = file as unknown as FileSectionInternals;
		internals.page.set('export');
		let exports = 0;
		let closes = 0;
		file.exportJson.subscribe(() => exports++);
		file.close.subscribe(() => closes++);

		const card = internals
			.actions()
			.find((action) => action.titleKey === 'pptx.backstage.card.json.title');
		expect(card).toBeDefined();
		if (card) {
			internals.run(card.event);
		}

		expect(exports).toBe(1);
		expect(closes).toBe(1);
	});
});

describe('save-as page .ppt card', () => {
	it('shows the Save .ppt card with its icon', () => {
		const file = createFileSection();
		const internals = file as unknown as FileSectionInternals;
		internals.page.set('saveAs');

		const card = internals
			.actions()
			.find((action) => action.titleKey === 'pptx.backstage.card.saveAsPpt.title');
		expect(card).toBeDefined();
		expect(card?.icon).toBe('97');
	});

	it('fires savePpt (and closes the backstage) when the card is clicked', () => {
		const file = createFileSection();
		const internals = file as unknown as FileSectionInternals;
		internals.page.set('saveAs');
		let saves = 0;
		let closes = 0;
		file.savePpt.subscribe(() => saves++);
		file.close.subscribe(() => closes++);

		const card = internals
			.actions()
			.find((action) => action.titleKey === 'pptx.backstage.card.saveAsPpt.title');
		expect(card).toBeDefined();
		if (card) {
			internals.run(card.event);
		}

		expect(saves).toBe(1);
		expect(closes).toBe(1);
	});
});

describe('save vs save as (host-owned storage reasons)', () => {
	it('fires savePptx from the .pptx Save As card and save from the Save nav item', () => {
		const file = createFileSection();
		const internals = file as unknown as FileSectionInternals & {
			selectPage: (id: string) => void;
		};
		const fired: string[] = [];
		file.save.subscribe(() => fired.push('save'));
		file.savePptx.subscribe(() => fired.push('savePptx'));
		internals.page.set('saveAs');
		const card = internals
			.actions()
			.find((action) => action.event === (file.savePptx as unknown as { emit: () => void }));
		expect(card).toBeDefined();
		internals.run(card!.event);
		internals.selectPage('save');
		expect(fired).toStrictEqual(['savePptx', 'save']);
	});
});

describe('backstage host containment', () => {
	it('sits on the viewer host box and closes on Escape pressed inside it', () => {
		const outside = document.createElement('button');
		const host = document.createElement('div');
		host.setAttribute('data-pptx-theme-root', '');
		const panel = document.createElement('div');
		const back = document.createElement('button');
		panel.append(back);
		host.append(panel);
		document.body.append(outside, host);
		vi.spyOn(host, 'getBoundingClientRect').mockReturnValue({
			left: 160,
			top: 40,
			width: 1000,
			height: 700,
		} as DOMRect);
		const file = createFileSection();
		// The template's `#panel` element, which the component reads through `viewChild`.
		(file as unknown as { panel: () => ElementRef<HTMLElement> }).panel = () =>
			new ElementRef(panel);
		const closes = vi.fn();
		file.close.subscribe(closes);
		file.ngAfterViewInit();
		expect([
			panel.style.left,
			panel.style.top,
			panel.style.width,
			panel.style.height,
		]).toStrictEqual(['160px', '40px', '1000px', '700px']);
		const escape = (target: Element) =>
			target.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
		escape(outside);
		expect(closes).not.toHaveBeenCalled();
		escape(back);
		expect(closes).toHaveBeenCalledOnce();
		file.ngOnDestroy();
		host.remove();
		outside.remove();
		vi.restoreAllMocks();
	});
});

describe('info page on a read-only deck', () => {
	const infoTitles = (file: RibbonFileSectionComponent): string[] => {
		const internals = file as unknown as FileSectionInternals & {
			page: { set: (id: string) => void };
		};
		internals.page.set('info');
		return internals.actions().map((action) => action.titleKey.split('.')[3] ?? '');
	};

	it('keeps every Info card on an editable deck', () => {
		expect(infoTitles(createFileSection())).toStrictEqual([
			'protect',
			'inspect',
			'embedFonts',
			'signatures',
			'versionHistory',
		]);
	});

	it('drops the commands that change the file when the deck is read-only', () => {
		const file = createFileSection();
		Object.defineProperty(file, 'canEdit', { value: () => false });
		expect(infoTitles(file)).toStrictEqual(['inspect', 'signatures']);
	});

	it('honours capabilities.edit: false from the host', () => {
		const file = createFileSection();
		Object.defineProperty(file, 'customization', {
			value: () => resolveCustomization({ capabilities: { edit: false } }),
		});
		expect(infoTitles(file)).toStrictEqual(['inspect', 'signatures']);
	});
});
