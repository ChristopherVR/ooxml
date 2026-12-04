/**
 * The chrome sheet selects panes and wrappers by state attributes instead of `:has()` (which
 * restyled the editor on every slide switch); the directive that attaches the sheet also keeps
 * those attributes current, and stops when the editor is destroyed.
 */
import { Component } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { afterEach, beforeAll, expect, test } from 'vitest';

import { EditorChromeStyleDirective } from './editor-chrome-style.directive';

@Component({
	standalone: true,
	imports: [EditorChromeStyleDirective],
	template: `<div data-pptx-editor-chrome>
		<span hidden pptxEditorChromeStyle></span>
		<div data-pptx-chrome="body">
			<main><div data-pptx-viewport></div></main>
		</div>
	</div>`,
})
class HostComponent {}

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
});
afterEach(() => {
	TestBed.resetTestingModule();
});

test('writes the chrome state attributes after render and removes them on destroy', async () => {
	const fixture = TestBed.createComponent(HostComponent);
	fixture.detectChanges();
	await fixture.whenStable();
	const element = fixture.nativeElement as HTMLElement;
	const stage = element.querySelector('main')!;
	expect(element.querySelector('style[data-pptx-editor-styles]')?.textContent).not.toContain(
		':has(',
	);
	expect(stage.getAttribute('data-pptx-viewport-host')).toBe('true');
	fixture.destroy();
	expect(stage.hasAttribute('data-pptx-viewport-host')).toBe(false);
});
