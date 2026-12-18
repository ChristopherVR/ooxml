import { html, nothing } from 'lit';
import { live } from 'lit/directives/live.js';
import type { VbaDebugValue, VbaEvaluationError } from 'ooxml-core/vba/run';
import { vbaGlyph } from '../icons';
import type { VbaTranslate } from '../strings/index';
import { MAX_EXPRESSION, MAX_WATCHES, watchKey, type EditorDebugger } from './debugger';

const TYPES: Readonly<Record<number, string>> = {
	0: 'Empty',
	1: 'Null',
	2: 'Integer',
	3: 'Long',
	4: 'Single',
	5: 'Double',
	6: 'Currency',
	7: 'Date',
	8: 'String',
	10: 'Error',
	11: 'Boolean',
	14: 'Decimal',
	17: 'Byte',
	20: 'LongLong',
};

function display(local: VbaDebugValue) {
	if (local.vt === 8) {
		const odd =
			local.tailByte === undefined
				? ''
				: ` + &H${local.tailByte.toString(16).toUpperCase().padStart(2, '0')}`;
		return JSON.stringify(local.value) + (local.truncated ? '…' : odd);
	}
	if (local.vt === 11) return local.value ? 'True' : 'False';
	return String(local.value ?? TYPES[local.vt]);
}

/** A failed evaluation in the reader's language; VBA's own errors keep their number and text. */
export function evaluationMessage(error: VbaEvaluationError, t: VbaTranslate): string {
	const { reason, name = '', number = 0, description = '' } = error;
	if (reason === 'name') return t('evaluateName', { name });
	if (reason === 'statement') return t('evaluateStatement');
	if (reason === 'frame') return t('evaluateFrame');
	if (reason === 'limit') return t('evaluateLimit');
	if (reason === 'type') return t('evaluateType');
	if (reason === 'syntax') return `${t('evaluateSyntax')} ${description}`.trim();
	return t('evaluateError', { number, description });
}

function header(t: VbaTranslate, watched: boolean) {
	return html`<thead
		><tr
			><th scope="col">${t(watched ? 'watchExpression' : 'localName')}</th
			><th scope="col">${t('localValue')}</th> <th scope="col">${t('localType')}</th></tr
		></thead
	>`;
}

function toggle(title: string, pinned: boolean, disabled: boolean, press: () => void) {
	return html`<button
		type="button"
		class="watch-toggle"
		aria-label=${title}
		title=${title}
		?disabled=${disabled}
		aria-pressed=${String(pinned)}
		@click=${press}
		>${pinned ? vbaGlyph('close') : html`<span aria-hidden="true">+</span>`}</button
	>`;
}

function locals(debug: EditorDebugger, t: VbaTranslate) {
	return html`<table aria-label=${t('locals')}>
		${header(t, false)}
		<tbody
			>${debug.current?.locals.map((item) => {
				const { name } = item;
				const pinned = debug.watches.has(watchKey(name));
				return html`<tr
					><th scope="row"
						>${toggle(
							t(pinned ? 'removeWatch' : 'addWatch', { name }),
							pinned,
							!pinned && debug.watches.size >= MAX_WATCHES,
							() => debug.watch(name),
						)}<bdi>${name}</bdi></th
					>
					<td><bdi>${display(item)}</bdi></td>
					<td>${TYPES[item.vt]}</td></tr
				>`;
			})}</tbody
		>
	</table>`;
}

function watches(debug: EditorDebugger, t: VbaTranslate) {
	const known = new Map(debug.current?.locals.map((item) => [item.name.toLowerCase(), item]));
	const add = (event: Event) => {
		event.preventDefault();
		const input = (event.currentTarget as HTMLFormElement).querySelector('input')!;
		if (debug.addWatch(input.value)) input.value = '';
	};
	const full = debug.watches.size >= MAX_WATCHES;
	return html`<form class="watch-add" @submit=${add}
			><input
				type="text"
				autocomplete="off"
				spellcheck="false"
				maxlength=${MAX_EXPRESSION}
				aria-label=${t('watchExpression')}
				placeholder=${t('watchPlaceholder')}
				?disabled=${full}
			/><button type="submit" ?disabled=${full}>${t('addExpression')}</button></form
		>${
			debug.watches.size
				? html`<table aria-label=${t('watches')}>
						${header(t, true)}
						<tbody
							>${[...debug.watches].map(([key, name]) => {
								const { value, error } = debug.result(key) ?? { value: known.get(key) };
								return html`<tr
									><th scope="row"
										>${toggle(t('removeWatch', { name }), true, false, () => debug.removeWatch(key))}<bdi
											>${name}</bdi
										></th
									>
									<td class=${error ? 'failed' : nothing}
										><bdi
											>${error ? evaluationMessage(error, t) : value ? display(value) : t('notAvailable')}</bdi
										></td
									>
									<td>${value ? TYPES[value.vt] : ''}</td></tr
								>`;
							})}</tbody
						>
					</table>`
				: html`<p>${t('noWatches')}</p>`
		}`;
}

/** The inspected frame is independent of the running frame. Only names are retained between pauses. */
export function renderInspector(debug: EditorDebugger, t: VbaTranslate, watched: boolean) {
	return html`${renderStack(debug, t)}${
		watched ? watches(debug, t) : debug.snapshot ? locals(debug, t) : nothing
	}`;
}

function renderStack(debug: EditorDebugger, t: VbaTranslate) {
	const snapshot = debug.snapshot;
	const frame = debug.current;
	if (!snapshot || !frame) return html`<p>${t('pauseToInspect')}</p>`;
	const origin = snapshot.deferredFrom;
	const failure = snapshot.conditionError;
	return html`${
			failure
				? html`<p class="failed" role="alert"
						>${t('conditionFailed', {
							line: (origin ?? snapshot.stack[0] ?? frame).line,
							reason: evaluationMessage(failure, t),
						})}</p
					>`
				: nothing
		}<div class="debug-stack">
			<label
				>${t('callStack')}<select
					.value=${live(String(debug.frame))}
					@change=${(event: Event) => debug.select((event.currentTarget as HTMLSelectElement).selectedIndex)}
				>
					${snapshot.stack.map(
						(item, index) =>
							html`<option value=${String(index)} ?selected=${debug.frame === index}
								>${item.module}.${item.procedure} ·
								${t('position', { line: item.line, column: item.column })}</option
							>`,
					)}
				</select></label
			>
			${snapshot.reason === 'assert' || snapshot.reason === 'stop' ? html`<code>${snapshot.reason === 'assert' ? 'Debug.Assert' : 'Stop'}</code>` : nothing}
			${origin ? t('deferredAt', { procedure: origin.procedure, line: origin.line }) : nothing}
			${snapshot.stackTruncated || frame.localsTruncated ? t('incompleteSnapshot') : nothing}
		</div>`;
}
