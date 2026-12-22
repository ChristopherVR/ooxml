import { loadMailMergeStationery, type EnvelopeOptions } from 'ooxml-core/docx/mail-merge';
import { saveDocx, type DocumentModel } from 'ooxml-core/docx';
import { markGenerated } from 'ooxml-core/docx/ui';
import { Selection } from 'prosemirror-state';
import { closeHistory } from 'prosemirror-history';
import { outgoingModel } from '../current-model';
import { checkbox, fieldset, labelled, numberInput, row, selectOf } from '../dialog-fields';
import type { EditorCore } from '../editor-core';
import { openMergedDocument } from '../file-commands';
import type { EditorLocale } from '../localization';
import { modelToDoc } from '../model-adapter';
import { mailingsReason, type MailingsCommand } from '../mailings-ribbon';
import { dialogMessage, dialogSubmit, type MailingsDialog } from './dialog';

type StationeryEngine = Awaited<ReturnType<typeof loadMailMergeStationery>>;

export async function withStationery(
	core: EditorCore,
	key: MailingsCommand,
	use: (engine: StationeryEngine) => void,
): Promise<void> {
	const { view, loadGeneration } = core;
	try {
		const engine = await loadMailMergeStationery();
		if (core.view === view && core.loadGeneration === loadGeneration && !mailingsReason(core, key))
			use(engine);
	} catch (cause) {
		if (core.view === view && core.loadGeneration === loadGeneration) core.host.reportError(cause);
	}
}

export function emptyBody(core: EditorCore): boolean {
	const [block] = core.model.blocks;
	return (
		core.model.blocks.length === 1 &&
		block?.type === 'paragraph' &&
		!block.contentControl &&
		!block.bookmarks?.length &&
		!block.permissions?.length &&
		block.runs.length === 1 &&
		!block.runs[0]?.text &&
		!core.view?.state.doc.firstChild?.content.size &&
		!core.model.sections?.some((section) => section.headers || section.footers)
	);
}

function textarea(): HTMLTextAreaElement {
	const input = document.createElement('textarea');
	input.rows = 3;
	input.maxLength = 4096;
	return input;
}

export function envelopeDialog(
	dialog: MailingsDialog,
	locale: EditorLocale,
	envelopeSizes: StationeryEngine['envelopeSizes'],
	apply: (options: EnvelopeOptions) => void,
): void {
	const { t } = dialog;
	const delivery = textarea();
	const returnAddress = textarea();
	const omit = checkbox(t('Omit return address'));
	const size = selectOf(envelopeSizes.map(({ id, label }) => [id, label]));
	const offset = () => numberInput(0, 12, 0.01);
	const deliveryLeft = offset();
	const deliveryTop = offset();
	const returnLeft = offset();
	const returnTop = offset();
	const tray = numberInput(0, 65535, 1);
	const position = (left: HTMLInputElement, top: HTMLInputElement) => ({
		leftTwips: left.valueAsNumber * 1440,
		topTwips: top.valueAsNumber * 1440,
	});
	const showReturn = () => {
		returnAddress.disabled = omit.input.checked;
		returnOffsets.disabled = omit.input.checked;
	};
	const returnOffsets = fieldset(
		t('Return address position'),
		row(labelled(t('From left (inches)'), returnLeft), labelled(t('From top (inches)'), returnTop)),
	);
	omit.input.addEventListener('change', showReturn);
	dialog.content.append(
		labelled(t('Delivery address'), delivery),
		labelled(t('Return address'), returnAddress),
		omit.wrapper,
		labelled(t('Envelope size'), size),
		fieldset(
			t('Delivery address position'),
			row(
				labelled(t('From left (inches)'), deliveryLeft),
				labelled(t('From top (inches)'), deliveryTop),
			),
		),
		returnOffsets,
		labelled(t('First-page printer tray (optional)'), tray),
	);
	const controls = [deliveryLeft, deliveryTop, returnLeft, returnTop, tray];
	const ok = dialogSubmit(dialog, locale, () => {
		const selected = envelopeSizes.find(({ id }) => id === size.value);
		if (!selected || controls.some((input) => !input.checkValidity())) return;
		const { valueAsNumber } = tray;
		dialog.close();
		apply({
			size: selected.id,
			delivery: delivery.value,
			returnAddress: returnAddress.value,
			omitReturnAddress: omit.input.checked,
			deliveryPosition: position(deliveryLeft, deliveryTop),
			returnPosition: position(returnLeft, returnTop),
			...(Number.isFinite(valueAsNumber) && { firstPageTray: valueAsNumber }),
		});
	});
	for (const input of controls)
		input.addEventListener(
			'input',
			() => (ok.disabled = controls.some((item) => !item.checkValidity())),
		);
}

export function applyDocument(
	core: EditorCore,
	model: DocumentModel,
	selectDelivery = false,
): void {
	const view = core.view;
	if (!view?.editable) return;
	const next = modelToDoc(model);
	const { doc } = view.state;
	const transaction = closeHistory(view.state.tr);
	if (!next.content.eq(doc.content))
		markGenerated(transaction, next.content).replaceWith(0, doc.content.size, next.content);
	for (const key of [
		'pageWidth',
		'pageHeight',
		'marginTop',
		'marginRight',
		'marginBottom',
		'marginLeft',
		'sections',
		'sectionParts',
		'mailMerge',
	])
		if (next.attrs[key] !== doc.attrs[key]) transaction.setDocAttribute(key, next.attrs[key]);
	if (selectDelivery) {
		const position = next.lastChild ? next.content.size - next.lastChild.nodeSize : 0;
		transaction.setSelection(Selection.near(transaction.doc.resolve(position), 1));
	} else if (model.blocks[0]?.type === 'table')
		transaction.setSelection(Selection.atStart(transaction.doc));
	view.dispatch(transaction);
}

export function startLabels(core: EditorCore, { blocks, page, sections }: DocumentModel): void {
	applyDocument(core, {
		...core.model,
		blocks,
		page,
		...(sections && { sections }),
		mailMerge: { ...core.model.mailMerge, mainDocumentType: 'mailingLabels' },
	});
}

export async function openLabels(
	core: EditorCore,
	model: DocumentModel,
	current: () => boolean,
): Promise<void> {
	const bytes = await saveDocx(outgoingModel(core, model), undefined, {
		packageKind: 'document',
		vbaProject: null,
	});
	if (current()) openMergedDocument(core.element, bytes, 'labels.docx');
}

export function labelUpdateIssue(dialog: MailingsDialog): void {
	dialogMessage(dialog, 'Choose a simple label grid with a small first label.');
	dialog.actions();
}
