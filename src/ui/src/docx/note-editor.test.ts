// @vitest-environment jsdom
import type { Block } from 'ooxml-core/docx';
import { afterEach, expect, it } from 'vitest';
import { attachHeaderFooterEditing } from './header-footer-editor';
import { attachNoteEditing } from './note-editor';

afterEach(() => document.body.replaceChildren());

const blocks: Block[] = [{ type: 'paragraph', id: 'p', runs: [{ text: 'Text' }] }];

it('offers the double-click on headers, footers and notes only while they can be edited', () => {
	const root = document.createElement('div');
	root.innerHTML = `<div class="dve-header-footer-slot" data-slot="default"><div class="dve-header-footer-body"></div></div>
		<li data-docx-note-id="2" data-docx-note-kind="footnote"><div class="dve-note-body"></div></li>`;
	document.body.append(root);
	let editable = false;
	attachHeaderFooterEditing(root, {
		content: () => ({ partName: 'word/header1.xml', blocks }),
		change: () => undefined,
		editable: () => editable,
	});
	attachNoteEditing(root, {
		note: (_kind, id) => ({ id, blocks }),
		change: () => undefined,
		editable: () => editable,
	});
	const targets = [...root.querySelectorAll<HTMLElement>('.dve-header-footer-slot, li')];
	const titles = () => {
		for (const target of targets) target.dispatchEvent(new Event('pointerenter'));
		return targets.map((target) => target.title);
	};
	expect(targets.map((target) => target.title)).toEqual(['', '']);

	// The mode can change without a new preview.
	editable = true;
	expect(titles()).toEqual(['Double-click to edit', 'Double-click to edit']);
	editable = false;
	expect(titles()).toEqual(['', '']);
});
