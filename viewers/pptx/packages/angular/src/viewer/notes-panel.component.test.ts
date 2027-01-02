/**
 * notes-panel.component.test.ts: proves the `notesStyle` input reaches the
 * seeded rich-editor HTML and the print output.
 *
 * No Angular TestBed in this package (see `action-settings-panel.component.
 * test.ts`), so this exercises the exact same shared call chain the
 * component's `seedActiveSurface()` / `printNotes()` use
 * (`resolveNotesSegments` -> `segmentsToEditorHtml`, and `buildNotesPrintHtml`)
 * to prove a deck's `<p:notesStyle>` level-0 font size reaches the rendered
 * notes text, then asserts the component/template WIRING against the real
 * source files, matching `comment-body.component.test.ts`'s pattern.
 */
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

import { buildNotesPrintHtml, resolveNotesSegments, segmentsToEditorHtml } from 'ooxml-ui/pptx';
import type { PptxSlide, PptxTextStyleLevels } from 'pptx-viewer-core';
import { describe, expect, it } from 'vitest';

const HERE = dirname(fileURLToPath(import.meta.url));

const plainNotesSlide: PptxSlide = {
	id: 's1',
	rId: 's1',
	slideNumber: 1,
	elements: [],
	notes: 'Speaker notes with no explicit font size',
};

// `PlaceholderTextLevelStyle.fontSize` is stored in CSS px; the cascade
// converts to points (px * 0.75) before it reaches a `TextStyle`.
const notesStyle: PptxTextStyleLevels = {
	0: { fontSize: 32 },
};

describe('notes panel notesStyle wiring (shared call chain)', () => {
	it('fills in the seeded rich-editor HTML font size from the notes-style default', () => {
		const withoutStyle = segmentsToEditorHtml(resolveNotesSegments(plainNotesSlide));
		expect(withoutStyle).not.toContain('font-size:32px');

		const withStyle = segmentsToEditorHtml(resolveNotesSegments(plainNotesSlide, notesStyle));
		expect(withStyle).toContain('font-size:32px');
	});

	it('never overrides a segment that already carries an explicit font size', () => {
		const explicitSlide: PptxSlide = {
			...plainNotesSlide,
			notesSegments: [{ text: 'explicit', style: { fontSize: 10 } }],
		};
		const html = segmentsToEditorHtml(resolveNotesSegments(explicitSlide, notesStyle));
		expect(html).toContain('font-size:10px');
		expect(html).not.toContain('font-size:32px');
	});

	it('carries the notes-style default into the printed notes page', () => {
		const html = buildNotesPrintHtml([plainNotesSlide], (n) => `Slide ${n}`, notesStyle);
		expect(html).toContain('24pt');
	});
});

describe('notes panel notesStyle source wiring', () => {
	const componentSource = readFileSync(join(HERE, 'notes-panel.component.ts'), 'utf-8');

	it('declares a notesStyle input typed as PptxTextStyleLevels', () => {
		expect(componentSource).toContain(
			'readonly notesStyle = input<PptxTextStyleLevels | undefined>(undefined);',
		);
	});

	it('shows the runs with notesStyle() and never edits them with it', () => {
		const calls = componentSource.match(/session\.(?:fill|command)\([^;]*;/g) ?? [];
		expect(calls.length).toBeGreaterThan(0);
		for (const call of calls) {
			expect(call).toMatch(/this\.notesStyle/);
		}
		expect(componentSource).not.toMatch(/resolveNotesSegments\([^)]*notesStyle/);
	});

	it('threads notesStyle() into the buildNotesPrintHtml call', () => {
		expect(componentSource).toMatch(
			/buildNotesPrintHtml\(\s*\[slide\],[\s\S]*?this\.notesStyle\(\)/,
		);
	});
});

describe('notes panel notesStyle template wiring', () => {
	it('binds [notesStyle] on both docked and mobile <pptx-notes-panel> instances', () => {
		const source = readFileSync(join(HERE, 'power-point-viewer.component.ts'), 'utf-8');
		const panelBlocks = source.split('<pptx-notes-panel').slice(1);
		expect(panelBlocks).toHaveLength(2);
		for (const block of panelBlocks) {
			expect(block).toContain('[notesStyle]="loader.notesMaster()?.notesStyle"');
		}
	});
});

describe('notes panel commit wiring', () => {
	const componentSource = readFileSync(join(HERE, 'notes-panel.component.ts'), 'utf-8');

	it('commits the plain text together with the rich segments', () => {
		expect(componentSource).toContain('readonly notesCommit = output<');
		expect(componentSource).toContain('segments: edit.segments');
	});

	it('flushes the rich editor on blur instead of waiting for the debounce', () => {
		const template = readFileSync(join(HERE, 'notes-panel.component.html'), 'utf-8');
		expect(template).toContain('(blur)="onRichBlur()"');
	});

	it('follows the notes of the slide and reports only an edit, through the shared session', () => {
		expect(componentSource).toMatch(
			/this\.session\.leave\(slide, this\.deckLoad\(\)\);\s+if \(left\) untracked\(\(\) => this\.commit\(left\)\);\s+const changed = this\.session\.sync\(slide\)/,
		);
		expect(componentSource).toContain('(edit = this.session.take()): void =>');
		expect(componentSource.match(/notesCommit\.emit\(/g)).toHaveLength(1);
	});

	it('routes both docked and mobile panels to the segment-aware host handler', () => {
		const source = readFileSync(join(HERE, 'power-point-viewer.component.ts'), 'utf-8');
		const panelBlocks = source.split('<pptx-notes-panel').slice(1);
		expect(panelBlocks).toHaveLength(2);
		for (const block of panelBlocks) {
			expect(block).toContain(
				'canvasEditing.onNotesUpdate($event.notes, $event.segments, $event.slideId)',
			);
		}
	});
});

describe('notes panel on a read-only deck', () => {
	const read = (name: string) => readFileSync(join(HERE, name), 'utf-8');

	it('offers no editing: no toolbar, no editable field, no edit reported', () => {
		const template = read('notes-panel.component.html');
		expect(template).toContain('@if (slide() && editable())');
		expect(template).toContain('showRich() && editable()');
		expect(template).toContain('[readOnly]="!editable()"');
		expect(template).toContain('placeholderKey() | translate');
		expect(read('notes-panel.component.ts')).toContain('if (edit && this.editable())');
	});

	it('is told so by the phone sheet, the only panel a read-only deck shows', () => {
		const phoneSheet = read('power-point-viewer.component.ts').split('<pptx-notes-panel').at(-1);
		expect(phoneSheet?.split('/>')[0]).toContain('[editable]="canEdit()"');
	});
});

describe('an equation of the notes', () => {
	it('opens the equation dialog, whose answer goes to the notes before the slide', () => {
		const source = (name: string) => readFileSync(join(HERE, name), 'utf8');
		expect(source('power-point-viewer.component.ts')).toContain('attachNotesEquations(root)');
		const handler = source('viewer-extra-dialogs.component.ts').split('onEquationInsert(omml')[1]!;
		expect(handler.indexOf('notesEquations.submit(omml)')).toBeGreaterThan(-1);
		expect(handler.indexOf('notesEquations.submit(omml)')).toBeLessThan(
			handler.indexOf('updateElementEquation('),
		);
		expect(source('viewer-extra-dialogs.component.ts')).toContain('(close)="svc.closeEquation()"');
	});

	it('is explained below both fields', () => {
		const template = readFileSync(join(HERE, 'notes-panel.component.html'), 'utf8');
		expect(template.match(/\[attr\.aria-describedby\]="equationHint\(\)/gu)).toHaveLength(2);
		expect(template).toContain('{{ hint | translate }}');
	});
});
