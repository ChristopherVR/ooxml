/** "Choose for each change" of the conflict dialog: a list with Mine or Theirs for each overlap. */
import { overlapTranslator, placeText } from './onedrive-overlap-strings.js';
import { escape } from './ui.js';

const SIDES = ['mine', 'theirs'];

function previewHtml(preview, t) {
	if (!preview) return `<span class="overlap-none">${escape(t('nothing'))}</span>`;
	const text = preview.text.replaceAll('\uFFFC', t('object'));
	const details = preview.details ?? [];
	return [
		text.trim()
			? `<bdi class="overlap-text">${escape(text)}</bdi>`
			: `<span class="overlap-none">${escape(t('noText'))}</span>`,
		details.length
			? `<span class="overlap-details"><span>${escape(t('details'))}:</span> ${details.map((entry) => `<code>${escape(entry)}</code>`).join(' ')}</span>`
			: '',
		preview.truncated ? `<span class="overlap-none">${escape(t('truncated'))}</span>` : '',
	].join('');
}

const reasonOf = ({ kind, mine }) =>
	kind === 'removed' ? (mine ? 'removedTheirs' : 'removedMine') : kind;

/** The list as HTML. Everything a document holds is escaped. */
export function overlapsHtml(overlaps, t) {
	const item = (overlap, at) => `<li><fieldset aria-describedby="overlap-${at}-why">
		<legend>${escape(placeText(overlap.place, t))}</legend>
		<p id="overlap-${at}-why" class="overlap-none">${escape(t(reasonOf(overlap)))}</p>
		${overlap.base ? `<div class="overlap-version"><strong>${escape(t('before'))}</strong>${previewHtml(overlap.base, t)}</div>` : ''}
		${SIDES.map((side) => `<label class="overlap-version overlap-option"><input type="radio" name="overlap-${at}" value="${side}" /><strong>${escape(t(side))}</strong>${previewHtml(overlap[side], t)}</label>`).join('')}
	</fieldset></li>`;
	return `<h3 id="overlaps-title" tabindex="-1">${escape(t('title'))}</h3>
		<p>${escape(t('note'))}</p>
		<div class="cloud-recovery-actions"><button type="button" data-overlap-all="mine">${escape(t('allMine'))}</button><button type="button" data-overlap-all="theirs">${escape(t('allTheirs'))}</button></div>
		<ol class="overlap-list">${overlaps.map(item).join('')}</ol>
		<p role="status" class="overlap-progress"></p>
		<div class="cloud-recovery-actions"><button type="button" class="primary" data-overlap-apply disabled>${escape(t('apply'))}</button><button type="button" data-overlap-back>${escape(t('back'))}</button></div>`;
}

/** The choices kept from an earlier list: those of overlaps that are still the same. */
export const keptChoices = (overlaps, choices = {}) =>
	Object.fromEntries(
		overlaps
			.filter(({ id }) => Object.hasOwn(choices, id) && SIDES.includes(choices[id]))
			.map(({ id }) => [id, choices[id]]),
	);

/**
 * The section to put into the dialog. Apply works once every overlap has a choice; `apply` gets
 * the choices by overlap id.
 */
export function createOverlapChooser({ overlaps, choices, locale, provider, apply, back }) {
	const t = overlapTranslator(locale, provider);
	const section = document.createElement('section');
	section.id = 'onedrive-overlaps';
	section.lang = locale;
	section.setAttribute('aria-labelledby', 'overlaps-title');
	section.innerHTML = overlapsHtml(overlaps, t);
	const inputs = [...section.querySelectorAll('input[type=radio]')];
	const overlapOf = (input) => overlaps[Number(input.name.slice('overlap-'.length))];
	const chosen = () =>
		Object.fromEntries(
			inputs.filter((input) => input.checked).map((input) => [overlapOf(input).id, input.value]),
		);
	const button = section.querySelector('[data-overlap-apply]');
	const status = section.querySelector('[role=status]');
	const update = () => {
		const count = Object.keys(chosen()).length;
		button.disabled = count !== overlaps.length;
		status.textContent = t('progress', { n: count, total: overlaps.length });
	};
	const kept = keptChoices(overlaps, choices);
	for (const input of inputs) input.checked = kept[overlapOf(input).id] === input.value;
	section.addEventListener('change', update);
	section.addEventListener('click', (event) => {
		const target = event.target.closest('button');
		const side = target?.dataset.overlapAll;
		if (side) {
			for (const input of inputs) input.checked = input.value === side;
			update();
		} else if (target === button) apply(chosen());
		else if (target && 'overlapBack' in target.dataset) back();
	});
	update();
	return section;
}
