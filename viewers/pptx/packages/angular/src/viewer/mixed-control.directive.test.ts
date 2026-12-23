/** The mixed state of a number box and a drop-down the Format pane draws, said in words. */
import { Component, CUSTOM_ELEMENTS_SCHEMA, signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { BrowserTestingModule, platformBrowserTesting } from '@angular/platform-browser/testing';
import { provideTranslateService, TranslateService } from '@ngx-translate/core';
import { afterEach, beforeAll, expect, it } from 'vitest';

import { componentSource } from './component-source.test-support';
import { MixedControlDirective } from './mixed-control.directive';
import { declareSignalFields } from './signal-inputs.test-support';

@Component({
	standalone: true,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	imports: [MixedControlDirective],
	template: `
		<pptx-ui-select [pptxMixed]="mixed()"></pptx-ui-select>
		<input type="number" [pptxMixed]="mixed()" />
	`,
})
class HostComponent {
	readonly mixed = signal(true);
}

beforeAll(() => {
	TestBed.initTestEnvironment(BrowserTestingModule, platformBrowserTesting());
	declareSignalFields(HostComponent, import.meta.dirname);
});
afterEach(() => TestBed.resetTestingModule());

it('says that a drop-down and a number box are mixed, and stops when they agree', () => {
	TestBed.configureTestingModule({
		imports: [HostComponent],
		providers: [provideTranslateService({ fallbackLang: 'en' })],
	});
	const translate = TestBed.inject(TranslateService);
	translate.setTranslation('en', { 'pptx.formatPane.mixed': 'Mixed' });
	translate.use('en');
	const fixture = TestBed.createComponent(HostComponent);
	fixture.detectChanges();
	const controls = [
		...(fixture.nativeElement as HTMLElement).querySelectorAll('pptx-ui-select, input'),
	];
	const state = () =>
		controls.map((control) => [
			control.hasAttribute('data-mixed'),
			control.getAttribute('aria-description'),
		]);
	expect(state()).toEqual([
		[true, 'Mixed'],
		[true, 'Mixed'],
	]);
	fixture.componentInstance.mixed.set(false);
	fixture.detectChanges();
	expect(state()).toEqual([
		[false, null],
		[false, null],
	]);
});

it('gives the state to every drop-down and number box of the field renderer', () => {
	const source = componentSource(import.meta.dirname, 'inspector-fields.component.ts');
	expect(source.match(/\[pptxMixed\]="field\.mixed"/gu)).toHaveLength(3);
});
