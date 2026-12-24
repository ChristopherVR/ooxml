// "Choose for each change" in the conflict dialog: one group of two radio buttons per overlap.
import { html, nothing, type TemplateResult } from 'lit';
import type { MergeChoices, MergeOverlap, MergePreview, MergeSide } from 'ooxml-core/embedding';
import type { ConflictText } from './conflict-text';

const SIDES = ['mine', 'theirs'] as const;

/** The choices kept from an earlier list: those of overlaps that are still the same. */
export function keptChoices(
	overlaps: readonly MergeOverlap[],
	choices: MergeChoices = {},
): Record<string, MergeSide> {
	return Object.fromEntries(
		overlaps
			.filter(({ id }) => Object.hasOwn(choices, id) && SIDES.includes(choices[id]!))
			.map(({ id }) => [id, choices[id]!]),
	);
}

/** The first overlap without a choice after `from`, starting over at the end; -1 when none is left. */
export function nextUnresolved(
	overlaps: readonly MergeOverlap[],
	choices: MergeChoices,
	from: number,
): number {
	const open = overlaps.flatMap(({ id }, at) => (choices[id] ? [] : [at]));
	return open.find((at) => at > from) ?? open[0] ?? -1;
}

const reasonOf = ({ kind, mine }: MergeOverlap) =>
	kind === 'removed' ? (mine ? 'removedTheirs' : 'removedMine') : kind;

function preview(value: MergePreview | null, { t }: ConflictText): TemplateResult {
	if (!value) return html`<span class="muted">${t('nothing')}</span>`;
	const text = value.text.replaceAll('\uFFFC', t('object'));
	const details = value.details ?? [];
	// The document's own language is not that of the dialog, hence the empty `lang`.
	return html`${
		text.trim()
			? html`<bdi class="excerpt" lang="">${text}</bdi>`
			: html`<span class="muted">${t('noText')}</span>`
	}${
		details.length
			? html`<span class="muted"
					>${t('details')}: ${details.map((entry) => html`<code dir="ltr">${entry}</code> `)}</span
				>`
			: nothing
	}${value.truncated ? html`<span class="muted">${t('truncated')}</span>` : nothing}`;
}

export interface OverlapListState {
	overlaps: readonly MergeOverlap[];
	choices: MergeChoices;
	text: ConflictText;
	/** Makes ids and radio group names unique to one dialog. */
	uid: string;
	choose(overlap: MergeOverlap, side: MergeSide): void;
}

export function overlapList({ overlaps, choices, text, uid, choose }: OverlapListState) {
	const { t } = text;
	const option = (overlap: MergeOverlap, at: number, side: MergeSide) =>
		html`<label class="version option"
			><input
				type="radio"
				name="${uid}-${at}"
				value=${side}
				.checked=${choices[overlap.id] === side}
				@change=${() => choose(overlap, side)}
			/><strong>${t(side)}</strong>${preview(overlap[side], text)}</label
		>`;
	return html`<ol class="overlaps">
		${overlaps.map(
			(overlap, at) =>
				html`<li data-overlap=${at}>
					<fieldset aria-describedby="${uid}-${at}-why">
						<legend>${text.place(overlap.place) || overlap.where}</legend>
						<p class="muted" id="${uid}-${at}-why">${t(reasonOf(overlap))}</p>
						${
							overlap.base
								? html`<div class="version"
										><strong>${t('before')}</strong>${preview(overlap.base, text)}</div
									>`
								: nothing
						}
						${SIDES.map((side) => option(overlap, at, side))}
					</fieldset>
				</li>`,
		)}
	</ol>`;
}
