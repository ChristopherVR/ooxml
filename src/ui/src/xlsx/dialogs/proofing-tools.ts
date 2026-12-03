// Review > Thesaurus and Translate: both read the active cell's text, ask the host's provider
// (`customization.proofing`) only when the user presses Look Up / Translate, and write the chosen
// result back as the cell's text.
import { target as sheetTarget, type EditorContext } from 'ooxml-core/xlsx/ui';
import { customizationOf } from '../customization';
import { button, showDialog } from './frame';
import { field, listBox, row, select, text, textArea, textInput } from './fields';

const cellText = (ctx: EditorContext): string => {
	const t = sheetTarget(ctx);
	const cell = t?.ws.rows.get(t.active.row)?.get(t.active.col);
	return typeof cell?.value === 'string' ? cell.value : '';
};

function replaceActiveText(ctx: EditorContext, value: string): void {
	const t = sheetTarget(ctx);
	if (t && value) t.session.setCellValue(t.sheet, t.active.row, t.active.col, value);
}

export async function openThesaurus(ctx: EditorContext): Promise<void> {
	const proofing = customizationOf(ctx).proofing;
	const provider = proofing.thesaurus;
	if (!provider) return;
	const original = cellText(ctx);
	const word = textInput(ctx, original.trim().split(/\s+/u)[0] ?? '');
	const results = listBox(ctx, 'Synonyms');
	const status = text(ctx, '', 'xve-note');
	status.setAttribute('role', 'status');
	const lookUp = button(ctx, 'Look Up');
	let busy = 0;
	const search = async () => {
		const query = word.value.trim();
		if (!query) return;
		const mine = ++busy;
		status.textContent = ctx.t('Looking up...');
		try {
			const found = await provider.lookup(query, { language: proofing.language ?? ctx.locale() });
			if (mine !== busy) return;
			results.setItems(found.map((value) => [value, value]));
			status.textContent = found.length ? '' : ctx.t('No synonyms found.');
		} catch {
			if (mine === busy)
				status.textContent = ctx.t('The thesaurus provider could not look this up.');
		}
	};
	lookUp.addEventListener('click', () => void search());
	word.addEventListener('keydown', (event) => {
		if (event.key !== 'Enter') return;
		event.preventDefault();
		event.stopPropagation();
		void search();
	});
	await showDialog<string>(ctx, {
		name: 'thesaurus',
		heading: 'Thesaurus',
		okLabel: 'Replace',
		body: [field(ctx, 'Look up', word), row(ctx, lookUp), results.element, status],
		opened: () => {
			word.focus();
			if (word.value) void search();
		},
		submit: () => {
			const choice = results.value();
			if (!choice) return undefined;
			const first = original.trim().split(/\s+/u)[0] ?? '';
			// A one-word cell becomes the synonym; longer text only has its first word swapped.
			replaceActiveText(ctx, original.trim() === first ? choice : original.replace(first, choice));
			return choice;
		},
	});
}

export async function openTranslate(ctx: EditorContext): Promise<void> {
	const proofing = customizationOf(ctx).proofing;
	const provider = proofing.translation;
	if (!provider?.languages.length) return;
	const source = textArea(ctx, cellText(ctx), 3);
	source.readOnly = true;
	const language = select(
		ctx,
		provider.languages.map((l) => [l.code, l.name] as const),
		undefined,
		true,
	);
	const output = textArea(ctx, '', 3);
	output.readOnly = true;
	const status = text(ctx, '', 'xve-note');
	status.setAttribute('role', 'status');
	const run = button(ctx, 'Translate');
	run.addEventListener('click', () => {
		if (!source.value.trim()) return;
		status.textContent = ctx.t('Translating...');
		void provider
			.translate(source.value, { to: language.value })
			.then((value) => {
				output.value = value;
				status.textContent = '';
			})
			.catch(() => {
				status.textContent = ctx.t('The translation provider could not translate this text.');
			});
	});
	await showDialog<string>(ctx, {
		name: 'translate',
		heading: 'Translate',
		okLabel: 'Replace',
		body: [
			field(ctx, 'Cell text', source),
			field(ctx, 'Translate to', language),
			row(ctx, run),
			field(ctx, 'Translation', output),
			status,
		],
		opened: () => language.focus(),
		submit: () => {
			if (!output.value.trim()) return undefined;
			replaceActiveText(ctx, output.value);
			return output.value;
		},
	});
}
