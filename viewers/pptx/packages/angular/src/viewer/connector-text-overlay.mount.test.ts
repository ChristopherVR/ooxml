/**
 * `ConnectorTextOverlayComponent` mounted for real (TestBed): what the label's elements carry when
 * the text style is not what it should be. The styles are bound as maps, because Angular reads a
 * `[style]` string with a parser of its own, which a browser does not agree with everywhere.
 *
 * Plain JIT has no signal-input transform, so the inputs are written straight into their signals
 * (see `image-renderer.mount.test.ts`).
 */
import type { InputSignal } from '@angular/core';
import { SIGNAL } from '@angular/core/primitives/signals';
import { TestBed } from '@angular/core/testing';
import type { ComponentFixture } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import type { TextStyle } from 'pptx-viewer-core';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';

import { ConnectorTextOverlayComponent } from './connector-text-overlay.component';

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
});

let fixture: ComponentFixture<ConnectorTextOverlayComponent> | undefined;

afterEach(() => {
	fixture?.destroy();
	fixture = undefined;
	TestBed.resetTestingModule();
	document.body.innerHTML = '';
});

function setInput(name: 'text' | 'segments' | 'textStyle', value: unknown): void {
	const signal = fixture!.componentInstance[name] as unknown as InputSignal<unknown>;
	const node = signal[SIGNAL] as {
		applyValueToInputSignal: (node: unknown, value: unknown) => void;
	};
	node.applyValueToInputSignal(node, value);
}

/** The label's container, block and first run, drawn with `textStyle` on all of them. */
function drawn(textStyle: Record<string, unknown>): CSSStyleDeclaration[] {
	fixture = TestBed.createComponent(ConnectorTextOverlayComponent);
	const style = textStyle as unknown as TextStyle;
	setInput('text', 'label');
	setInput('segments', [{ text: 'label', style }]);
	setInput('textStyle', style);
	fixture.detectChanges();
	const root = fixture.nativeElement as HTMLElement;
	return [
		'.pptx-ng-connector-text',
		'.pptx-ng-connector-text__block',
		'.pptx-ng-connector-text__run',
	].map((selector) => root.querySelector<HTMLElement>(selector)!.style);
}

describe('ConnectorTextOverlayComponent', () => {
	it('draws the alignment, font and colour of the text', () => {
		const [container, block, run] = drawn({ align: 'dist', fontSize: 14, color: '#224466' });
		expect(container!.textAlign).toBe('justify');
		expect(container!.display).toBe('flex');
		expect(block!.fontSize).toBe('14px');
		expect(run!.color).not.toBe('');
	});

	it.each(['align', 'color', 'fontFamily'])('keeps %s inside its own property', (field) => {
		const styles = drawn({ [field]: 'url("a)b;min-width:7px;c")' });
		for (const style of styles) expect(style.minWidth).toBe('');
		expect(styles[0]!.textAlign).toBe('center');
		expect(fixture!.nativeElement.textContent).toContain('label');
	});

	it.each(['align', 'color'])('draws the label when %s is an address with a bracket', (field) => {
		drawn({ [field]: 'url("data:image/svg+xml,a)b")' });
		expect(fixture!.nativeElement.textContent).toContain('label');
	});
});
