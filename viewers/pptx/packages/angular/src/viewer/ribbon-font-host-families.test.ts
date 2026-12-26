/**
 * The Home tab's font family picker offers the host's fonts (the `fonts` input, through
 * `EmbeddedFontsService.hostFontFamilies`) ahead of the families added in File > Options this
 * session, each once.
 */
import { Injector, runInInjectionContext, signal } from '@angular/core';
import { describe, expect, it } from 'vitest';

import { CustomFontsService } from './custom-fonts.service';
import { EditorStateService } from './editor-state.service';
import { EmbeddedFontsService } from './embedded-fonts.service';
import { RibbonFontControlsComponent } from './ribbon-font-controls.component';

describe('ribbonFontControlsComponent host font families', () => {
	it('lists the host families before the custom ones, without duplicates', () => {
		const custom = new CustomFontsService();
		custom.register('Uploaded Face');
		custom.register('host sans');
		const injector = Injector.create({
			providers: [
				{ provide: EditorStateService, useValue: { selectedIds: () => [] } },
				{ provide: CustomFontsService, useValue: custom },
				{
					provide: EmbeddedFontsService,
					useValue: { hostFontFamilies: signal(['Host Sans', 'Host Serif']) },
				},
			],
		});
		const component = runInInjectionContext(injector, () => new RibbonFontControlsComponent());
		const view = (
			component as unknown as {
				pickerView(): { controls: Record<string, { items?: unknown }> };
			}
		).pickerView();
		const items = JSON.stringify(view.controls['home.font.fontFamily']?.items);
		const at = (name: string) => items.indexOf(`"${name}"`);
		expect(at('Host Sans')).toBeGreaterThan(-1);
		expect(at('Host Serif')).toBeGreaterThan(at('Host Sans'));
		expect(at('Uploaded Face')).toBeGreaterThan(at('Host Serif'));
		expect(items).not.toContain('"host sans"');
	});
});
