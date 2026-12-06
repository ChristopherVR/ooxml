/**
 * The VBA editor's bottom panes: the Immediate window (Debug.Print output streamed from the
 * host) and the error list, as two tabs.
 *
 * @module vba/editor/editor-bottom
 */
import { html } from 'lit';
import type { VbaTranslate } from '../strings/index';
import { renderProblems, type Problem } from './editor-panels';

export type BottomTab = 'immediate' | 'errors';

export interface BottomState {
	tab: BottomTab;
	immediate: readonly string[];
	problems: readonly Problem[];
}

export interface BottomActions {
	select(tab: BottomTab): void;
	clear(): void;
	open(problem: Problem): void;
}

export function renderBottom(state: BottomState, t: VbaTranslate, actions: BottomActions) {
	const errors = state.problems.filter((problem) => problem.severity === 'error').length;
	const tab = (id: BottomTab, label: string) =>
		html`<button
			type="button"
			role="tab"
			id=${`tab-${id}`}
			aria-selected=${String(state.tab === id)}
			aria-controls=${`panel-${id}`}
			tabindex=${state.tab === id ? '0' : '-1'}
			@click=${() => actions.select(id)}
			>${label}</button
		>`;
	return html`<div class="bottom"
		><div class="tab-row"
			><div class="tabs" role="tablist"
				>${tab('immediate', t('immediate'))}${tab(
					'errors',
					errors ? `${t('errorList')} (${errors})` : t('errorList'),
				)}</div
			><button
				type="button"
				class="clear"
				?hidden=${state.tab !== 'immediate'}
				@click=${actions.clear}
				>${t('clearImmediate')}</button
			></div
		><div
			id="panel-immediate"
			role="tabpanel"
			aria-labelledby="tab-immediate"
			?hidden=${state.tab !== 'immediate'}
		>
			<pre
				class="immediate-log"
				role="log"
				aria-live="polite"
				aria-labelledby="tab-immediate"
				tabindex="0"
				.textContent=${state.immediate.join('\n')}
			></pre></div
		><div
			id="panel-errors"
			role="tabpanel"
			aria-labelledby="tab-errors"
			?hidden=${state.tab !== 'errors'}
			>${renderProblems(state.problems, t, actions.open)}</div
		></div
	>`;
}
