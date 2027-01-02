/**
 * viewer-dialogs.service.test.ts: what the speaker notes ask of the equation dialog, with the real
 * services and the real component that holds the dialog.
 */
import { signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';

import { CollaborationService } from './collaboration.service';
import { CustomFontsService } from './custom-fonts.service';
import { EditorStateService } from './editor-state.service';
import { EmbeddedFontsService } from './embedded-fonts.service';
import { LoadContentService } from './load-content.service';
import { Rendering3DService } from './rendering-3d.service';
import { ViewerCompareService } from './viewer-compare.service';
import { ViewerCustomShowsService } from './viewer-custom-shows.service';
import { ViewerCustomizationService } from './viewer-customization.service';
import { ViewerDialogsService } from './viewer-dialogs.service';
import { ViewerExtraDialogsComponent } from './viewer-extra-dialogs.component';
import { ViewerOptionsService } from './viewer-options.service';

const OMML = { 'm:oMath': { 'm:r': { 'm:t': 'x' } } };

let root: HTMLElement;
let dialogs: ViewerDialogsService;
let customization: ViewerCustomizationService;
const apply = vi.fn(() => true);
const closed = vi.fn();

/** What a notes field does on a double click on an equation, or for a new one. */
function ask(omml?: Record<string, unknown>): HTMLElement {
	const field = root.appendChild(document.createElement('div'));
	field.dispatchEvent(
		new CustomEvent('pptx-notes-equation', { bubbles: true, detail: { omml, apply, closed } }),
	);
	return field;
}

const addElement = vi.fn();

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
});

beforeEach(() => {
	apply.mockClear();
	closed.mockClear();
	addElement.mockClear();
	const unused = [
		CustomFontsService,
		ViewerOptionsService,
		ViewerCompareService,
		ViewerCustomShowsService,
		LoadContentService,
		EmbeddedFontsService,
		Rendering3DService,
		CollaborationService,
	];
	TestBed.configureTestingModule({
		providers: [
			ViewerCustomizationService,
			ViewerDialogsService,
			{ provide: EditorStateService, useValue: { addElement, dirty: signal(false) } },
			...unused.map((provide) => ({ provide, useValue: null })),
		],
	});
	customization = TestBed.inject(ViewerCustomizationService);
	dialogs = TestBed.inject(ViewerDialogsService);
	root = document.createElement('div');
	dialogs.attachNotesEquations(root);
});

afterEach(() => TestBed.resetTestingModule());

describe('the equation dialog for the speaker notes', () => {
	it('opens with their equation, and gives them the answer', () => {
		dialogs.openEquationEdit('shape-1', {});
		const field = ask(OMML);
		expect(dialogs.showEquation()).toBe(true);
		expect(dialogs.editingEquationOmml()).toBe(OMML);
		expect(dialogs.editingEquationElementId()).toBeNull();
		expect(field.hasAttribute('data-under-dialog')).toBe(true);

		const answer = { 'm:oMath': {} };
		const holder = TestBed.runInInjectionContext(() => new ViewerExtraDialogsComponent());
		holder.onEquationInsert(answer);
		expect(apply).toHaveBeenCalledExactlyOnceWith(answer);
		expect(field.hasAttribute('data-under-dialog')).toBe(false);
		expect(dialogs.showEquation()).toBe(false);
		expect(closed).not.toHaveBeenCalled();
		expect(addElement).not.toHaveBeenCalled();
	});

	it('goes back to them when it is closed, and is for the slide then', () => {
		ask();
		dialogs.closeEquation();
		expect(dialogs.showEquation()).toBe(false);
		expect(closed).toHaveBeenCalledOnce();
		dialogs.openEquationInsert();
		TestBed.runInInjectionContext(() => new ViewerExtraDialogsComponent()).onEquationInsert(OMML);
		expect(apply).not.toHaveBeenCalled();
		expect(addElement).toHaveBeenCalledOnce();
	});

	it('stays closed when the host removed it', () => {
		customization.api.setCustomization({ hiddenDialogs: ['equation'] });
		const field = ask(OMML);
		expect(dialogs.showEquation()).toBe(false);
		expect(field.hasAttribute('data-under-dialog')).toBe(false);
	});
});
