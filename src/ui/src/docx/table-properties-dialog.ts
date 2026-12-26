import { signedTwips, twips, type DocumentModel, type TableCellMargins } from 'ooxml-core/docx';
import type { WordTableTools } from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import {
	checkbox,
	dialogButton,
	fieldset,
	labelled,
	numberInput,
	row,
	selectOf,
	setTriState,
} from './dialog-fields';
import type { FormatDialog } from './font-dialog';
import { focusView } from './focus-view';
import { createCellAlignmentField } from './table-cell-alignment-dialog';
import { createCellMarginFields } from './table-cell-margins-dialog';
import { localizeElement, type EditorLocale } from './localization';
import {
	applyTableProperties,
	tableOfNode,
	tablePropertiesContext,
	type TableRowProperties,
	type RowPatch,
} from './table-properties';
import {
	createDialogShell,
	dialogActions,
	isDialogOpen,
	setDialogOpen,
	onDialogDismiss,
	localizeDialog,
} from './dialog-shell';

/** The gap offered when spacing between cells is first allowed. */
const FIRST_GAP_INCHES = 0.02;

export function createTablePropertiesDialog(
	viewOf: () => EditorView | undefined,
	modelOf: () => DocumentModel | undefined = () => undefined,
	/** Reads and sets the spacing between cells; without them the option is off. */
	tools?: Pick<WordTableTools, 'setTableCellSpacing' | 'tableCellGap'>,
): FormatDialog {
	const element = createDialogShell('Table properties', 'dve-format-dialog');
	const alignment = selectOf([
		['left', 'Left'],
		['center', 'Center'],
		['right', 'Right'],
	]);
	const indent = numberInput(-22, 22, 0.01);
	const specified = checkbox('Specify height');
	const height = numberInput(0.01, 22, 0.01);
	const rule = selectOf([
		['atLeast', 'At least'],
		['exact', 'Exactly'],
	]);
	const split = checkbox('Allow row to break across pages');
	const header = checkbox('Repeat as header row at the top of each page');
	const sides = ['top', 'bottom', 'left', 'right'] as const;
	const margins = Object.fromEntries(
		sides.map((side) => [side, numberInput(0, 22, 0.005)]),
	) as Record<(typeof sides)[number], HTMLInputElement>;
	const spaced = checkbox('Allow spacing between cells');
	const gap = numberInput(0, 22, 0.01);
	const bodyOnly = document.createElement('p');
	bodyOnly.id = 'dve-table-spacing-reason';
	bodyOnly.textContent = 'Only for tables in the document body.';
	const note = document.createElement('p');
	note.textContent =
		'Row settings apply to selected rows. Cell margins apply to selected cells; untouched overrides are kept.';
	const message = document.createElement('p');
	message.id = 'dve-table-properties-measurement-error';
	message.setAttribute('role', 'alert');
	const cancel = dialogButton('Cancel');
	const ok = dialogButton('OK', true);
	const actions = dialogActions(cancel, ok);
	const cellMargins = createCellMarginFields(() => validate());
	const cellAlignment = createCellAlignmentField();
	const content = [
		fieldset(
			'Table',
			row(labelled('Table alignment', alignment), labelled('Indent from left (inches)', indent)),
		),
		fieldset(
			'Row',
			specified.wrapper,
			row(labelled('Height (inches)', height), labelled('Row height is', rule)),
			split.wrapper,
			header.wrapper,
		),
		fieldset(
			'Default cell margins (inches)',
			row(labelled('Top', margins.top), labelled('Bottom', margins.bottom)),
			row(labelled('Left', margins.left), labelled('Right', margins.right)),
		),
		fieldset(
			'Default cell spacing',
			spaced.wrapper,
			row(labelled('Spacing between cells (inches)', gap)),
			bodyOnly,
		),
		cellMargins.element,
		cellAlignment.element,
		note,
		message,
		actions,
	];
	let locale: EditorLocale = 'en';
	const changed = new Set<string>();
	const controls = {
		alignment,
		indent,
		specified: specified.input,
		height,
		rule,
		split: split.input,
		header: header.input,
		spaced: spaced.input,
		gap,
		...margins,
	};
	const validate = () => {
		height.disabled = rule.disabled = !specified.input.checked;
		indent.disabled = alignment.value !== 'left';
		gap.disabled = spaced.input.disabled || !spaced.input.checked;
		const invalid = Object.entries(controls).filter(
			([key, control]) =>
				(changed.has(key) || (key === 'height' && changed.has('specified'))) &&
				control instanceof HTMLInputElement &&
				control.type === 'number' &&
				!control.disabled &&
				(!Number.isFinite(control.valueAsNumber) ||
					control.valueAsNumber < Number(control.min) ||
					control.valueAsNumber > Number(control.max)),
		);
		if (invalid.some(([, control]) => control === height)) {
			height.setAttribute('aria-invalid', 'true');
			height.setAttribute('aria-describedby', message.id);
		} else {
			height.removeAttribute('aria-invalid');
			height.removeAttribute('aria-describedby');
		}
		ok.disabled = invalid.length > 0 || !cellMargins.valid();
		message.textContent = ok.disabled ? 'Enter a measurement within the displayed range.' : '';
		localizeElement(message, locale);
		return !ok.disabled;
	};
	for (const [key, control] of Object.entries(controls)) {
		control.addEventListener('input', () => {
			changed.add(key);
			validate();
		});
		control.addEventListener('change', () => {
			changed.add(key);
			validate();
		});
	}
	spaced.input.addEventListener('change', () => {
		if (!spaced.input.checked || gap.value) return;
		gap.value = String(FIRST_GAP_INCHES);
		validate();
	});
	let opener: HTMLElement | undefined;
	const hide = (restoreToOpener = true) => {
		setDialogOpen(element, false);
		element.replaceChildren();
		if (!restoreToOpener || !opener?.isConnected) focusView(viewOf());
		opener = undefined;
	};
	const submit = () => {
		const view = viewOf();
		if (!view || !validate()) return;
		const patch: RowPatch = {};
		if (changed.has('specified') || changed.has('height') || changed.has('rule')) {
			if (!specified.input.checked) {
				patch.heightTwips = undefined;
				patch.heightRule = undefined;
			} else {
				if (changed.has('specified') || changed.has('height'))
					patch.heightTwips = twips(Math.round(Number(height.value) * 1440));
				if (rule.value && (changed.has('rule') || changed.has('specified')))
					patch.heightRule = rule.value === 'exact' ? 'exact' : 'atLeast';
			}
		}
		if (changed.has('split')) patch.cantSplit = !split.input.checked;
		if (changed.has('header')) patch.header = header.input.checked;
		const marginPatch: TableCellMargins = {};
		for (const side of sides)
			if (changed.has(side))
				marginPatch[side] = signedTwips(Math.round(Number(margins[side].value) * 1440));
		const selected = alignment.value;
		const horizontal =
			changed.has('alignment') &&
			(selected === 'left' || selected === 'center' || selected === 'right')
				? selected
				: undefined;
		const context = tablePropertiesContext(view.state);
		const model = changed.has('spaced') || changed.has('gap') ? modelOf() : undefined;
		const table = context && tableOfNode(model, context.table);
		const gapTwips = spaced.input.checked ? Math.round(gap.valueAsNumber * 1440) : undefined;
		if (
			applyTableProperties(view, patch, marginPatch, cellMargins.patch(), cellAlignment.patch(), {
				...(horizontal !== undefined && { alignment: horizontal }),
				...(!indent.disabled &&
					changed.has('indent') && {
						indentTwips: signedTwips(Math.round(Number(indent.value) * 1440)),
					}),
				...(model &&
					table &&
					tools && {
						cellSpacing: {
							model,
							table: tools.setTableCellSpacing(table, gapTwips, model.tableStyles),
						},
					}),
			})
		)
			hide(false);
	};
	cancel.addEventListener('click', () => hide());
	ok.addEventListener('click', submit);
	onDialogDismiss(element, hide);
	element.addEventListener('keydown', (event) => {
		if (event.key === 'Enter' && event.target instanceof HTMLInputElement) {
			event.preventDefault();
			submit();
		}
	});
	return {
		element,
		close: hide,
		setLocale(next) {
			locale = next;
		},
		get isOpen() {
			return isDialogOpen(element);
		},
		open(trigger) {
			const view = viewOf();
			const context = view && tablePropertiesContext(view.state);
			if (!view?.editable || !context) return;
			changed.clear();
			element.replaceChildren(...content);
			localizeDialog(element, locale);
			alignment.value =
				context.table.attrs.alignment ?? context.table.attrs.styleAlignment ?? 'left';
			const indentTwips: unknown =
				context.table.attrs.indentTwips ?? context.table.attrs.styleIndentTwips;
			indent.value = String(typeof indentTwips === 'number' ? indentTwips / 1440 : 0);
			const common = <T>(read: (properties: TableRowProperties) => T): T | null => {
				const values = context.rows.map((row) => read(row.properties));
				return values.every((value) => value === values[0]) ? values[0]! : null;
			};
			setTriState(
				specified.input,
				common((p) => p.heightTwips != null),
			);
			const heightTwips = common((p) => p.heightTwips ?? null);
			height.value = heightTwips == null ? '' : String(heightTwips / 1440);
			rule.value = common((p) => p.heightRule ?? 'atLeast') ?? '';
			setTriState(
				split.input,
				common((p) => !p.cantSplit),
			);
			setTriState(
				header.input,
				common((p) => Boolean(p.header)),
			);
			for (const side of sides)
				margins[side].value = String(
					(context.margins[side] ?? context.inheritedMargins[side] ?? 0) / 1440,
				);
			const model = modelOf();
			const table = tools && tableOfNode(model, context.table);
			const gapTwips = table && tools.tableCellGap(table, model?.tableStyles);
			spaced.input.disabled = !table;
			bodyOnly.hidden = Boolean(table);
			if (table) spaced.input.removeAttribute('aria-describedby');
			else spaced.input.setAttribute('aria-describedby', bodyOnly.id);
			spaced.input.checked = table
				? gapTwips !== undefined
				: Boolean(context.table.attrs.cellSpacingView);
			// Two decimals, as Word shows it; an untouched box writes nothing.
			gap.value = gapTwips === undefined ? '' : String(Number((gapTwips / 1440).toFixed(2)));
			cellMargins.load(context);
			cellAlignment.load(context);
			validate();
			opener = trigger;
			opener?.focus();
			setDialogOpen(element, true);
			specified.input.focus();
		},
	};
}
