// Data > Edit Links: the workbook's links to other files with Update Values, Change Source, Break
// Link and Startup Prompt, as Excel's dialog. Linked files reach the editor only through the host's
// `dataSources.linkedWorkbooks` provider or a file the user picks here; nothing is fetched.
import {
	LinkError,
	breakLink,
	changeLinkSource,
	externalLinksOf,
	linkTargetProblem,
	setLinkValues,
	setStartupPrompt,
	startupPromptOf,
} from 'ooxml-core/xlsx/links';
import type { ExternalLink, UpdateLinksPrompt } from 'ooxml-core/xlsx';
import { dataEditBlock, displayAddress, target } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { pickFile } from '../file-commands';
import { callProvider } from './provider-call';
import { el, field, invalid, listBox, radios, text, textInput } from './fields';
import { button, showDialog } from './frame';
import { confirmDialog } from './prompts';

type Target = NonNullable<ReturnType<typeof target>>;

const NO_PROVIDER =
	'Updating values needs the host to provide the linked files. Use Change Source to choose a file.';

const message = (error: unknown): string =>
	error instanceof LinkError
		? error.message
		: error instanceof Error
			? error.message
			: String(error);

/** Where a link points, for the list. */
const label = (link: ExternalLink, index: number): string =>
	`[${index + 1}] ${displayAddress(link.target) || link.kind}`;

const PROMPTS: ReadonlyArray<readonly [UpdateLinksPrompt, string]> = [
	['userSet', 'Let users choose to display the alert or not'],
	['never', "Don't display the alert and don't update automatic links"],
	['always', "Don't display the alert and update links"],
];

/** Startup Prompt: what happens to links when the workbook opens. */
async function startupPrompt(ctx: EditorContext, t: Target): Promise<void> {
	const group = radios(ctx, 'When this workbook opens', PROMPTS, startupPromptOf(t.workbook));
	await showDialog<boolean>(ctx, {
		name: 'startup-prompt',
		heading: 'Startup Prompt',
		body: [group.element],
		opened: () => group.inputs.find((i) => i.checked)?.focus(),
		submit: () => {
			setStartupPrompt(t.session, group.get() as UpdateLinksPrompt);
			return true;
		},
	});
}

/** Reads the linked values from `bytes` and installs them. */
async function updateFrom(
	t: Target,
	index: number,
	file: { bytes: Uint8Array; name?: string | undefined },
): Promise<void> {
	const { readLinkedValues } = await import('ooxml-core/xlsx/load');
	const cache = await readLinkedValues(t.workbook, index, file.bytes, file.name);
	setLinkValues(t.session, index, cache);
}

/** Change Source: a new address, with Browse to choose a local file whose values then replace the cache. */
async function changeSource(
	ctx: EditorContext,
	t: Target,
	index: number,
	link: ExternalLink,
): Promise<boolean> {
	const input = textInput(ctx, link.target);
	let picked: { bytes: Uint8Array; name: string } | undefined;
	const browse = button(ctx, 'Browse...');
	browse.addEventListener('click', () => {
		void pickFile(ctx.root, '.xlsx,.xlsm,.xlsb,.xls,.csv').then((file) => {
			if (!file) return;
			picked = file;
			input.value = file.name;
		});
	});
	const done = await showDialog<boolean>(ctx, {
		name: 'change-source',
		heading: 'Change Source',
		body: [
			field(ctx, 'Change links to:', input),
			text(ctx, 'Browse chooses a file on this device and reads its values now.'),
		],
		buttons: [browse],
		opened: () => {
			input.focus();
			input.select();
		},
		submit: async () => {
			input.removeAttribute('aria-invalid');
			const problem = linkTargetProblem(input.value);
			if (problem) return invalid(ctx, input, 'Enter the file to link to.');
			const file = picked && picked.name === input.value ? picked : undefined;
			try {
				const { readLinkedValues } = await import('ooxml-core/xlsx/load');
				const cache = file
					? await readLinkedValues(t.workbook, index, file.bytes, file.name)
					: undefined;
				t.session.batch('Change link source', () => {
					changeLinkSource(t.session, index, input.value);
					if (cache) setLinkValues(t.session, index, cache);
				});
				return true;
			} catch (error) {
				return invalid(ctx, input, message(error));
			}
		},
	});
	return done === true;
}

export function openEditLinks(ctx: EditorContext): Promise<undefined> {
	const found = target(ctx);
	if (!found) return Promise.resolve(undefined);
	const t: Target = found;
	const status = new Map<string, string>();
	const list = listBox(
		ctx,
		'Source',
		() => sync(),
		() => void change(),
	);
	const details = el(ctx, 'div', 'xve-note');
	details.setAttribute('role', 'status');
	const links = (): readonly ExternalLink[] => externalLinksOf(t.workbook);
	const chosen = (): { link: ExternalLink; index: number } | undefined => {
		const index = Number(list.value());
		const link = links()[index];
		return link ? { link, index } : undefined;
	};
	const update = button(ctx, 'Update Values');
	const changeButton = button(ctx, 'Change Source...');
	const breakButton = button(ctx, 'Break Link');
	const prompt = button(ctx, 'Startup Prompt...');
	const provider = ctx.dataSources?.()?.linkedWorkbooks;
	const describe = (link: ExternalLink, key: string): string => {
		const sheets = link.sheetNames.length ? link.sheetNames.join(', ') : ctx.t('None');
		const when = link.updatedAt
			? ctx.t('Updated {time}', { time: new Date(link.updatedAt).toLocaleTimeString(ctx.locale()) })
			: ctx.t('Values are those saved in the workbook');
		return `${ctx.t('Type')}: ${ctx.t(link.kind === 'workbook' ? 'Workbook' : 'Other link')}. ${ctx.t('Sheets')}: ${sheets}. ${status.get(key) ?? when}`;
	};
	function sync(): void {
		const pick = chosen();
		const isBook = pick?.link.kind === 'workbook';
		const blocked = dataEditBlock(ctx);
		const reason = blocked ? ctx.t(blocked) : '';
		update.disabled = !pick || !isBook || !provider || !!blocked;
		update.title = reason || (!provider ? ctx.t(NO_PROVIDER) : '');
		changeButton.disabled = !pick || !isBook || !!blocked;
		breakButton.disabled = !pick || !!blocked;
		prompt.disabled = !!blocked;
		for (const b of [changeButton, breakButton, prompt]) b.title = reason;
		details.textContent = pick
			? describe(pick.link, pick.link.part || String(pick.index))
			: ctx.t('This workbook has no links to other files.');
	}
	const refresh = (): void => {
		const keep = list.value();
		list.setItems(links().map((link, i) => [String(i), label(link, i)] as const));
		const items = links();
		if (items.length) list.select(keep !== undefined && items[Number(keep)] ? keep : '0');
		sync();
	};
	async function updateValues(): Promise<void> {
		const pick = chosen();
		if (!pick || !provider) return;
		const key = pick.link.part || String(pick.index);
		try {
			const file = await callProvider((signal) =>
				provider.resolve({ target: pick.link.target, index: pick.index, signal }),
			);
			if (!file) status.set(key, ctx.t('Error: the source could not be found.'));
			else {
				await updateFrom(t, pick.index, file);
				status.delete(key);
				ctx.toast(
					ctx.t('Updated the values of {name}.', { name: displayAddress(pick.link.target) }),
					'info',
				);
			}
		} catch (error) {
			status.set(key, `${ctx.t('Error')}: ${message(error)}`);
		}
		refresh();
	}
	async function change(): Promise<void> {
		const pick = chosen();
		if (!pick || pick.link.kind !== 'workbook') return;
		if (await changeSource(ctx, t, pick.index, pick.link)) refresh();
	}
	update.addEventListener('click', () => void updateValues());
	changeButton.addEventListener('click', () => void change());
	breakButton.addEventListener('click', () => {
		const pick = chosen();
		if (!pick) return;
		void confirmDialog(ctx, {
			heading: 'Break Link',
			message:
				'Breaking the link replaces formulas that use it with their current values. You can undo this.',
			okLabel: 'Break Link',
		}).then((ok) => {
			if (!ok) return;
			try {
				const result = breakLink(t.session, pick.index);
				ctx.toast(
					ctx.t('Broke the link: {formulas} formula(s) now hold their values.', {
						formulas: result.formulas,
					}),
					'info',
				);
			} catch (error) {
				ctx.toast(ctx.t(message(error)), 'warning');
			}
			refresh();
		});
	});
	prompt.addEventListener('click', () => void startupPrompt(ctx, t));
	refresh();
	return showDialog<boolean>(ctx, {
		name: 'edit-links',
		heading: 'Edit Links',
		okLabel: null,
		cancelLabel: 'Close',
		wide: true,
		buttons: [update, changeButton, breakButton, prompt],
		body: [list.element, details],
		opened: () => list.element.focus(),
	}).then(() => undefined);
}
