/**
 * Source-text guards for the Angular Fill section (no TestBed here, see
 * `vitest.config.ts`): the fields are the shared fill descriptors, and the
 * stop rows, swatches and picture source report the shared fill actions.
 */
import { describe, expect, it } from 'vitest';

import { componentSource } from './component-source.test-support';

const section = componentSource(import.meta.dirname, 'shape-fill-section.component.ts');
const gradient = componentSource(import.meta.dirname, 'gradient-picker.component.ts');
const pattern = componentSource(import.meta.dirname, 'pattern-fill-panel.component.ts');

describe('shapeFillSectionComponent', () => {
	it('draws the shared fill descriptors around the projected solid colour', () => {
		expect(section).toContain('SHAPE_FILL_MODE_SECTIONS');
		expect(section).toContain('shapeFillOptionsSections(this.loader?.themeColorMap())');
		expect(section.indexOf('[sections]="modeSections"')).toBeLessThan(
			section.indexOf('<ng-content />'),
		);
		expect(section.indexOf('<ng-content />')).toBeLessThan(
			section.indexOf('[sections]="optionSections()"'),
		);
		// A picture-filled shape shows its own tile and stretch.
		expect(section).toContain('shapeFillStyleOf(this.element())');
		expect(section).toContain('@if (view().stops)');
		expect(section).toContain('@if (view().pattern)');
		expect(section).toContain("shapeFillPatch(this.style(), { type: 'imageUrl', url })");
	});

	it('draws the stop rows and swatches from the shared view and reports shared actions', () => {
		expect(gradient).toContain('resolveShapeFillView');
		// No swatch is marked while the selected shapes disagree on the stop.
		expect(gradient).toContain(
			`[selectedRef]="mixed(control('color', stop.index)) ? undefined : stop.colorRef"`,
		);
		expect(gradient).toContain('(pick)="onStopThemePick($event, stop.index)"');
		expect(gradient).toContain(
			"this.act({ type: 'stopColor', index, hex: commit.hex, ref: commit.ref });",
		);
		// A native pick carries no theme ref, so the shared action clears the stop's.
		expect(gradient).toContain("this.act({ type: 'stopColor', index, hex: target.value });");
		expect(pattern).toContain('data-testid="fill-pattern-swatch"');
		expect(pattern).toContain("this.act({ type: 'patternPreset', preset });");
	});

	it('draws a brightness slider per stop that reports the shared action with the deck theme', () => {
		expect(gradient).toContain('data-testid="fill-gradient-stop-brightness"');
		expect(gradient).toContain('[value]="stop.brightness"');
		expect(gradient).toContain(
			"this.act({ type: 'stopBrightness', index, brightness: numberOf(event) });",
		);
		expect(gradient).toContain('themeColorMap: this.loader?.themeColorMap()');
	});

	it('paints gallery swatches and argument labels from the shared options', () => {
		const fields = componentSource(import.meta.dirname, 'inspector-fields.component.ts');
		expect(fields).toContain('[style.background]="option.previewBackground || null"');
		expect(fields).toContain('inspectorOptionLabel(option, ngxTranslate(this.translation))');
		expect(fields).not.toContain('option.label ?? (option.labelKey | translate)');
	});
});
