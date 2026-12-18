import { html } from 'lit';
import { live } from 'lit/directives/live.js';
import { vbaGlyph } from '../icons';
import type { VbaTranslate } from '../strings/index';
import { MAX_EXPRESSION, type EditorDebugger } from './debugger';

/** Every breakpoint with its condition; a run in progress keeps the ones it started with. */
export function renderBreakpoints(
	debug: EditorDebugger,
	t: VbaTranslate,
	open: (module: string, line: number) => void,
) {
	if (!debug.breakpoints.length) return html`<p>${t('noBreakpoints')}</p>`;
	return html`<table class="breakpoints" aria-label=${t('breakpoints')}>
		<thead
			><tr
				><th scope="col">${t('breakpoint')}</th><th scope="col">${t('breakpointCondition')}</th></tr
			></thead
		>
		<tbody
			>${debug.breakpoints.map(({ module, line, condition = '' }) => {
				const at = { module, line };
				const typed = ({ currentTarget }: Event) => (currentTarget as HTMLInputElement).value;
				const remove = t('removeBreakpoint', at);
				return html`<tr
					><th scope="row"
						><button
							type="button"
							class="watch-toggle"
							aria-label=${remove}
							title=${remove}
							?disabled=${debug.running}
							@click=${() => debug.toggle(module, line)}
							>${vbaGlyph('close')}</button
						><button type="button" @click=${() => open(module, line)}
							>${t('breakpointAt', at)}</button
						></th
					>
					<td
						><input
							type="text"
							autocomplete="off"
							spellcheck="false"
							maxlength=${MAX_EXPRESSION}
							data-point=${`${module}:${line}`}
							aria-label=${t('conditionFor', at)}
							placeholder=${t('conditionPlaceholder')}
							.value=${live(condition)}
							?disabled=${debug.running}
							@input=${(event: Event) => debug.setCondition(module, line, typed(event))}
							@change=${(event: Event) => debug.setCondition(module, line, typed(event).trim())} /></td
				></tr>`;
			})}</tbody
		>
	</table>`;
}
