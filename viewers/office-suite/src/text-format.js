import { $, task } from './ui.js';

// A short list for Word. A selection in another typeface or size always keeps its own entry.
const families = [
	'Aptos',
	'Arial',
	'Calibri',
	'Cambria',
	'Consolas',
	'Courier New',
	'Georgia',
	'Segoe UI',
	'Times New Roman',
	'Verdana',
];
const sizes = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 32, 36, 48, 60, 72];
const actions = {
	bold: 'onBold',
	italic: 'onItalic',
	underline: 'onUnderline',
	fontFamily: 'onFontFamilyChange',
	fontSize: 'onFontSizeChange',
	alignment: 'onAlignmentChange',
};

export function canFormat(props, key) {
	return Boolean(
		props?.canEdit && props.enabled?.[key] !== false && typeof props[actions[key]] === 'function',
	);
}

export function formatChoices(options, current) {
	const values = options.map(String);
	if (current == null) values.unshift('');
	else if (!values.includes(String(current))) values.unshift(String(current));
	return values;
}

function selectControl(select, key, run) {
	let previous;
	select.onchange = () => {
		if (select.value) run(key, key === 'fontSize' ? Number(select.value) : select.value);
	};
	return (props, options) => {
		const values = formatChoices(options, props[key]);
		// An editor sends a fresh snapshot on every selection change. Leave a native picker alone
		// unless its actual entries change, including a custom point size or a mixed selection.
		if (
			!previous ||
			previous.length !== values.length ||
			previous.some((v, i) => v !== values[i])
		) {
			select.replaceChildren(
				...values.map((value) => {
					const option = new Option(value || 'Mixed', value);
					option.disabled = !value;
					return option;
				}),
			);
			previous = values;
		}
		select.disabled = !canFormat(props, key);
		select.value = String(props[key] ?? '');
	};
}

/** The same controls move into a native popover when the command bar runs out of room. */
export function mountTextFormat(current, render, pressedState) {
	const panel = $('doc-format');
	const toggle = $('doc-format-toggle');
	const bar = panel.closest('.document-commandbar');
	const buttons = [...panel.querySelectorAll('button')];
	const coarse = matchMedia('(pointer: coarse)');
	let showing = false;
	function layout() {
		const barWidth = bar.clientWidth;
		const compact = barWidth < (coarse.matches ? 1140 : 970);
		if (panel.hasAttribute('popover') !== compact) panel.toggleAttribute('popover', compact);
		toggle.hidden = !showing || !compact;
		if (compact && showing)
			panel.style.setProperty('--format-top', bar.getBoundingClientRect().bottom + 4 + 'px');
	}
	const observer = new ResizeObserver(layout);
	observer.observe(bar);
	coarse.addEventListener('change', layout);
	panel.addEventListener('beforetoggle', (event) => {
		if (event.newState === 'open') layout();
	});
	// Word puts the caret back into the selection after formatting and handles Escape there.
	// Dismiss our top layer first, including when the editor now holds keyboard focus.
	window.addEventListener(
		'keydown',
		(event) => {
			if (
				event.key !== 'Escape' ||
				event.isComposing ||
				event.defaultPrevented ||
				!panel.matches(':popover-open')
			)
				return;
			event.preventDefault();
			event.stopPropagation();
			panel.hidePopover();
			toggle.focus();
		},
		true,
	);
	function run(key, value) {
		task(() => {
			// Re-read the active tab and selection after any edit, permission change or review.
			const props = current();
			if (canFormat(props, key)) return props[actions[key]](value);
		}).then(render);
	}
	const font = selectControl($('doc-font'), 'fontFamily', run);
	const size = selectControl($('doc-size'), 'fontSize', run);
	for (const button of buttons) {
		const { format, align } = button.dataset;
		button.onclick = () => run(format ?? 'alignment', align);
	}
	return (props) => {
		if (showing !== !!props) {
			showing = !!props;
			if (!showing && panel.matches(':popover-open')) panel.hidePopover();
			panel.hidden = !showing;
			layout();
		}
		if (!props) return;
		font(props, props.options?.fontFamilies ?? families);
		size(props, props.options?.fontSizes ?? sizes);
		for (const button of buttons) {
			const { format, align } = button.dataset;
			const key = format ?? 'alignment';
			button.hidden = !!(
				align &&
				props.options?.alignments &&
				!props.options.alignments.some((a) => a.value === align)
			);
			button.disabled = !canFormat(props, key);
			const value = props[key];
			button.setAttribute(
				'aria-pressed',
				pressedState(align && value !== null ? value === align : value),
			);
		}
	};
}
