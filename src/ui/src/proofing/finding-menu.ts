/** What the context menu of an editor offers for a marked word or passage, the same in every product. */
import type { ProofingChecker, ProofingMark } from 'ooxml-core/proofing';
import type { OfficeMenuItem } from '../controls';
import { proofingText } from './proofing-strings';

const PREFIX = 'proofing:';
/** Suggestions offered, as many as Office shows. */
const SUGGESTIONS = 5;

export interface FindingMenu {
	/** Names the finding: `Spelling: teh`. */
	readonly label: string;
	readonly items: OfficeMenuItem[];
	/** Runs the row `id`. */
	run(id: string): void;
}

export interface FindingMenuHost {
	readonly locale: string;
	readonly canEdit: boolean;
	/** Puts a suggestion in the place of the finding, as one step to undo. */
	replace(value: string): void;
	/** The user's dictionary refused the word. */
	failed(message: string): void;
}

/** The finding in words, for a menu's name and for announcements. */
export function describeFinding(mark: ProofingMark, locale: string): string {
	const kind = proofingText(locale)(mark.kind === 'spelling' ? 'Spelling' : 'Grammar');
	return [`${kind}: ${mark.text}`, mark.message].filter(Boolean).join('. ');
}

export function findingMenu(
	mark: ProofingMark,
	checker: ProofingChecker,
	host: FindingMenuHost,
): FindingMenu {
	const text = proofingText(host.locale);
	const suggestions = mark.suggestions.slice(0, SUGGESTIONS);
	const commands = new Map<string, () => void>();
	const row = (id: string, label: string, run?: () => void): OfficeMenuItem => {
		commands.set(PREFIX + id, run ?? (() => {}));
		return { id: PREFIX + id, label, ...(run ? {} : { disabled: true }) };
	};
	const items = suggestions.map((value, index) =>
		row(String(index), value, host.canEdit ? () => host.replace(value) : undefined),
	);
	if (!items.length) items.push(row('none', text('(No suggestions)')));
	items[0]!.heading = mark.message ?? text(mark.kind === 'spelling' ? 'Spelling' : 'Grammar');
	const ignore = row('ignore', text('Ignore Once'), () => checker.ignore(mark));
	items.push(
		{ ...ignore, separatorBefore: true },
		row('ignore-all', text('Ignore All'), () => checker.ignoreAll(mark)),
	);
	if (checker.canAdd(mark))
		items.push(
			row('add', text('Add to Dictionary'), () => {
				checker
					.add(mark)
					.catch(() => host.failed(text('The word could not be added to the dictionary.')));
			}),
		);
	return {
		label: describeFinding(mark, host.locale),
		items,
		run: (id) => commands.get(id)?.(),
	};
}
