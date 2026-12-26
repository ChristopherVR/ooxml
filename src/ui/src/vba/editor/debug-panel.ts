// Loaded on demand by the editor: a value imported from a module that the editor holds as well would
// split that module out of its bundle, so those come through `EditorDebugger` and the arguments.
import { html, nothing, type TemplateResult } from 'lit';
import { live } from 'lit/directives/live.js';
import type { VbaDebugMember, VbaDebugValue } from 'ooxml-core/vba/run';
import type { VbaTranslate } from '../strings/index';
import type { EditorDebugger } from './debugger';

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

function isContainer(value: VbaDebugValue): boolean {
	return value.vt === 9 || value.vt === 36 || value.vt >= 8192;
}

function display(local: VbaDebugValue) {
	if (isContainer(local)) return local.typeName === 'Nothing' ? 'Nothing' : '';
	if (local.vt === 8) {
		const odd =
			local.tailByte === undefined
				? ''
				: ` + &H${local.tailByte.toString(16).toUpperCase().padStart(2, '0')}`;
		return JSON.stringify(local.value) + (local.truncated ? '…' : odd);
	}
	if (local.vt === 11) return local.value ? 'True' : 'False';
	return String(local.value ?? TYPES[local.vt] ?? '');
}

function editableValue(local: VbaDebugValue): string {
	if (local.vt === 8) return `"${String(local.value ?? '').replace(/"/g, '""')}"`;
	if (local.vt === 11) return local.value ? 'True' : 'False';
	return String(local.value ?? TYPES[local.vt] ?? '');
}

function typeLabel(value: VbaDebugValue): string {
	return value.typeName ?? TYPES[value.vt] ?? '';
}

function memberExpr(parentExpr: string, memberName: string): string {
	return memberName.startsWith('(') ? `${parentExpr}${memberName}` : `${parentExpr}.${memberName}`;
}

function header(t: VbaTranslate, watched: boolean) {
	return html`<thead
		><tr
			><th scope="col">${t(watched ? 'watchExpression' : 'localName')}</th
			><th scope="col">${t('localValue')}</th> <th scope="col">${t('localType')}</th></tr
		></thead
	>`;
}

function toggle(
	title: string,
	remove: TemplateResult | null,
	disabled: boolean,
	press: () => void,
) {
	return html`<button
		type="button"
		class="watch-toggle"
		aria-label=${title}
		title=${title}
		?disabled=${disabled}
		aria-pressed=${String(!!remove)}
		@click=${press}
		>${remove ?? html`<span aria-hidden="true">+</span>`}</button
	>`;
}

function expandToggle(name: string, expanded: boolean, t: VbaTranslate, press: () => void) {
	const label = t(expanded ? 'collapseVariable' : 'expandVariable', { name });
	return html`<button
		type="button"
		class="expand-toggle"
		aria-expanded=${String(expanded)}
		aria-label=${label}
		title=${label}
		@click=${press}
		><span aria-hidden="true">${expanded ? '▾' : '▸'}</span></button
	>`;
}

function renderValueCell(
	debug: EditorDebugger,
	t: VbaTranslate,
	item: VbaDebugValue,
	expr: string,
	allowEdit: boolean,
) {
	if (allowEdit && debug.canAssign && !isContainer(item)) {
		if (debug.editingPath === expr) {
			const submit = (event: Event) => {
				event.preventDefault();
				void debug.assignValue(expr, debug.editDraft);
			};
			const onKeyDown = (event: KeyboardEvent) => {
				if (event.key === 'Escape') {
					event.preventDefault();
					event.stopPropagation();
					debug.cancelEdit();
				}
			};
			return html`<td>
				<form class="value-edit-form" @submit=${submit}>
					<input
						type="text"
						class="value-edit-input"
						autocomplete="off"
						spellcheck="false"
						maxlength=${debug.maxExpression}
						aria-label=${t('editValueFor', { name: expr })}
						.value=${live(debug.editDraft)}
						?disabled=${debug.assigning}
						@input=${(event: Event) =>
							debug.setEditDraft((event.currentTarget as HTMLInputElement).value)}
						@keydown=${onKeyDown}
					/>
					<button type="submit" ?disabled=${debug.assigning}>${t('ok')}</button>
					<button type="button" ?disabled=${debug.assigning} @click=${() => debug.cancelEdit()}
						>${t('cancel')}</button
					>
				</form>
				${
					debug.editError
						? html`<div class="failed" role="alert">${debug.explain(debug.editError, t)}</div>`
						: nothing
				}
			</td>`;
		}
		return html`<td class="value-cell"
			><bdi>${display(item)}</bdi
			><button
				type="button"
				class="value-edit"
				aria-label=${t('editVariable', { name: expr })}
				title=${t('editVariable', { name: expr })}
				@click=${() => debug.startEdit(expr, editableValue(item))}
				>${t('edit')}</button
			></td
		>`;
	}
	return html`<td><bdi>${display(item)}</bdi></td>`;
}

function renderMemberRows(
	debug: EditorDebugger,
	t: VbaTranslate,
	members: readonly VbaDebugMember[],
	parentExpr: string,
	parentPath: string,
	depth: number,
	allowEdit: boolean,
	remove?: TemplateResult,
): TemplateResult[] {
	const rows: TemplateResult[] = [];
	for (const item of members) {
		const { name } = item;
		const expr = parentExpr ? memberExpr(parentExpr, name) : name;
		const path = parentPath ? `${parentPath}/${name}` : name;
		const hasMembers = !!item.members?.length;
		const expanded = hasMembers && debug.isExpanded(path);
		const pinned = depth === 0 && remove ? debug.isWatched(name) : false;
		rows.push(
			html`<tr data-depth=${String(depth)} data-path=${path}
				><th scope="row" style=${depth > 0 ? `--_depth: ${depth}` : nothing}
					>${
						depth === 0 && remove
							? toggle(
									t(pinned ? 'removeWatch' : 'addWatch', { name }),
									pinned ? remove : null,
									!pinned && debug.watchesFull,
									() => debug.watch(name),
								)
							: nothing
					}${hasMembers ? expandToggle(name, expanded, t, () => debug.toggleExpand(path)) : nothing}<bdi
						>${name}</bdi
					></th
				>
				${renderValueCell(debug, t, item, expr, allowEdit)}
				<td>${typeLabel(item)}</td></tr
			>`,
		);
		if (expanded && item.members) {
			rows.push(...renderMemberRows(debug, t, item.members, expr, path, depth + 1, allowEdit));
			if (item.membersTruncated)
				rows.push(
					html`<tr data-depth=${String(depth + 1)} class="members-truncated"
						><th scope="row" colspan="3" style=${`--_depth: ${depth + 1}`}
							>${t('membersTruncated')}</th
						></tr
					>`,
				);
		}
	}
	return rows;
}

function locals(debug: EditorDebugger, t: VbaTranslate, remove: TemplateResult) {
	const items: readonly VbaDebugMember[] = debug.variables ?? debug.current?.locals ?? [];
	return html`<table aria-label=${t('locals')}>
		${header(t, false)}
		<tbody>${renderMemberRows(debug, t, items, '', '', 0, true, remove)}</tbody>
	</table>`;
}

function watches(debug: EditorDebugger, t: VbaTranslate, remove: TemplateResult) {
	const known = new Map(
		(debug.variables ?? debug.current?.locals ?? []).map((item) => [item.name.toLowerCase(), item]),
	);
	const add = (event: Event) => {
		event.preventDefault();
		const input = (event.currentTarget as HTMLFormElement).querySelector('input')!;
		if (debug.addWatch(input.value)) input.value = '';
	};
	const full = debug.watchesFull;
	return html`<form class="watch-add" @submit=${add}
			><input
				type="text"
				autocomplete="off"
				spellcheck="false"
				maxlength=${debug.maxExpression}
				aria-label=${t('watchExpression')}
				placeholder=${t('watchPlaceholder')}
				?disabled=${full}
			/><button type="submit" ?disabled=${full}>${t('addExpression')}</button></form
		>${
			debug.watches.size
				? html`<table aria-label=${t('watches')}>
						${header(t, true)}
						<tbody
							>${[...debug.watches].flatMap(([key, name]) => {
								const { value, error } = debug.result(key) ?? { value: known.get(key) };
								const path = `watch:${key}`;
								const hasMembers = !!value?.members?.length;
								const expanded = hasMembers && debug.isExpanded(path);
								const out: TemplateResult[] = [
									html`<tr data-depth="0" data-path=${path}
										><th scope="row"
											>${toggle(t('removeWatch', { name }), remove, false, () =>
												debug.removeWatch(key),
											)}${
												hasMembers
													? expandToggle(name, expanded, t, () => debug.toggleExpand(path))
													: nothing
											}<bdi>${name}</bdi></th
										>
										<td class=${error ? 'failed' : nothing}
											><bdi
												>${
													error
														? debug.explain(error, t)
														: value
															? display(value)
															: t('notAvailable')
												}</bdi
											></td
										>
										<td>${value ? typeLabel(value) : ''}</td></tr
									>`,
								];
								if (expanded && value?.members) {
									out.push(...renderMemberRows(debug, t, value.members, name, path, 1, false));
									if (value.membersTruncated)
										out.push(
											html`<tr data-depth="1" class="members-truncated"
												><th scope="row" colspan="3" style="--_depth: 1"
													>${t('membersTruncated')}</th
												></tr
											>`,
										);
								}
								return out;
							})}</tbody
						>
					</table>`
				: html`<p>${t('noWatches')}</p>`
		}`;
}

/** The inspected frame is independent of the running frame. Only names are retained between pauses.
 * `remove` is the glyph of a button that removes a watch. */
export function renderInspector(
	debug: EditorDebugger,
	t: VbaTranslate,
	watched: boolean,
	remove: TemplateResult,
) {
	return html`${renderStack(debug, t)}${
		watched ? watches(debug, t, remove) : debug.snapshot ? locals(debug, t, remove) : nothing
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
							reason: debug.explain(failure, t),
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
