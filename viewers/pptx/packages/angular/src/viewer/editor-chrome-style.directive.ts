import { afterNextRender, DestroyRef, Directive, ElementRef, inject } from '@angular/core';
import { EDITOR_CHROME_CSS, observeEditorChromeState } from 'ooxml-ui/pptx';

/**
 * Angular templates extract style tags; attach the bundled shared sheet directly, and once the
 * editor is rendered, the observer that writes the state attributes the sheet selects on.
 */
@Directive({ selector: '[pptxEditorChromeStyle]', standalone: true })
export class EditorChromeStyleDirective {
	constructor() {
		const host = inject(ElementRef<HTMLElement>).nativeElement;
		const style = host.ownerDocument.createElement('style');
		style.setAttribute('data-pptx-editor-styles', '');
		style.textContent = EDITOR_CHROME_CSS;
		host.appendChild(style);
		let stop: (() => void) | undefined;
		inject(DestroyRef).onDestroy(() => stop?.());
		afterNextRender(() => {
			stop = observeEditorChromeState(style);
		});
	}
}
