import { computed, Directive, effect, ElementRef, inject, input } from '@angular/core';
import { TranslateService } from '@ngx-translate/core';
import { isControlMixed, showMixedControl } from 'ooxml-ui/pptx';
import type { MixedControl } from 'ooxml-ui/pptx';

import { FormatSelectionService } from './live-paragraph-style';
import { homeLanguage } from './ribbon-home-lang';

/** Whether the elements the Format pane formats disagree on what `control` shows. */
export function injectMixedControls(): (control: MixedControl) => boolean {
	const selection = inject(FormatSelectionService, { optional: true });
	return (control) => isControlMixed(selection?.elements() ?? [], control);
}

/**
 * A slider, colour box, number box or drop-down in the mixed state: `[pptxMixed]` is whether it is,
 * or the control whose value the selection may disagree on.
 */
@Directive({ selector: 'input[pptxMixed], pptx-ui-select[pptxMixed]', standalone: true })
export class MixedControlDirective {
	readonly pptxMixed = input.required<boolean | MixedControl>();
	private readonly translation = inject(TranslateService, { optional: true });
	private readonly language = homeLanguage(this.translation);
	private readonly disagrees = injectMixedControls();
	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private readonly mixed = computed(() => {
		const mixed = this.pptxMixed();
		return typeof mixed === 'string' ? this.disagrees(mixed) : mixed;
	});

	constructor() {
		effect(() => {
			this.language();
			const label = this.translation?.instant('pptx.formatPane.mixed') as string | undefined;
			showMixedControl(this.host.nativeElement, this.mixed(), label ?? 'Mixed');
		});
	}
}
