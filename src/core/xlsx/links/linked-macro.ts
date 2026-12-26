// Which linked workbook a button's kept macro means. Reads the link table only: nothing is opened,
// fetched or run here, and what is unclear stays inert. The caller asks the user first, showing
// `file`, `target` and `procedure` as they are given here.
import { linkTargetProblem } from '../edit/external-links';
import type { KeptMacro } from '../edit/kept-macro';
import type { Workbook } from '../model';
import type { ExternalLink } from '../model-links';
import { buttonAssignment } from '../read/form-button';
import { externalLinksOf } from './external-eval';

export interface LinkedMacro {
	/** `Procedure` or `Module.Procedure`, checked as a local assignment is. */
	procedure: string;
	/** Zero-based position in `externalLinksOf`, as `LinkedWorkbookRequest.index` counts. */
	index: number;
	/** The link target as the workbook stores it. */
	target: string;
	/** The file name at the end of the target. */
	file: string;
	link: ExternalLink;
}

/** Formats whose `[n]` counts the external references of the workbook in order. */
const COUNTED: ReadonlySet<Workbook['format']> = new Set(['xlsx', 'xlsm', 'xltx', 'xltm', 'xlam']);

/**
 * Characters that make a name read as something else in a question to the user: controls, line and
 * paragraph separators, marks that reorder text (`cod.exe` as `exe.doc`) and all that shows nothing.
 */
const MISLEADING = /[\p{Cc}\p{Default_Ignorable_Code_Point}\p{Bidi_Control}\u2028\u2029\u2800]/u;

/** The longest name a file system takes. */
const MAX_FILE_NAME = 255;

/** The last part of a path or address, with its percent escapes read. */
function fileOf(target: string): string | undefined {
	const isAddress = /^[a-z][a-z0-9+.-]+:\/\//i.test(target);
	const path = isAddress ? target.replace(/[?#].*$/s, '') : target;
	const leaf = path.slice(Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1);
	let name = leaf;
	try {
		// A path in a relationship is escaped as an address is; a plain `100%.xlsm` is not.
		name = decodeURIComponent(leaf);
	} catch {
		// Not an escape: the name as stored.
	}
	return name && !/[\\/]/.test(name) ? name : undefined;
}

/** `'Other book.xlsm'!Run` and `Other.xlsm!Run`: the book as written and the procedure. */
function namedBook(assignment: string): { book: string; procedure: string } | undefined {
	const at = assignment.lastIndexOf('!');
	if (at <= 0) return undefined;
	const raw = assignment.slice(0, at);
	const quoted = /^'((?:[^']|'')+)'$/.exec(raw)?.[1]?.replaceAll("''", "'");
	const book = quoted ?? (/^[^'\s]+$/.test(raw) ? raw : undefined);
	// `[Book.xlsm]Sheet1` names a sheet as well, which no saved assignment needs.
	if (!book || /[[\]]/.test(book)) return undefined;
	return { book, procedure: assignment.slice(at + 1) };
}

function linkIndexOf(macro: KeptMacro, links: readonly ExternalLink[]) {
	if (macro.link !== undefined) return { index: macro.link - 1, procedure: macro.name };
	const named = namedBook(macro.name);
	if (!named) return undefined;
	// The user is shown the link's own target, so a folder in the assignment, which could disagree
	// with it, is not weighed against it.
	const wanted = named.book.toLowerCase();
	if (/[\\/]/.test(wanted)) return undefined;
	const found = links.flatMap((link, index) =>
		link.kind === 'workbook' && fileOf(link.target)?.toLowerCase() === wanted ? [index] : [],
	);
	return found.length === 1 ? { index: found[0]!, procedure: named.procedure } : undefined;
}

/**
 * The link and procedure of a macro kept for another workbook, or undefined when the workbook
 * does not name exactly one: an expression, a missing, ambiguous or non-workbook link, an address
 * Edit Links would refuse, or a name that could mislead the user.
 */
export function linkedMacroOf(workbook: Workbook, macro: KeptMacro): LinkedMacro | undefined {
	if (macro.kind !== 'workbook' || !COUNTED.has(workbook.format)) return undefined;
	const links = externalLinksOf(workbook);
	const at = linkIndexOf(macro, links);
	const link = at && links[at.index];
	if (!link || link.kind !== 'workbook') return undefined;
	const { target } = link;
	const file = linkTargetProblem(target) ? undefined : fileOf(target);
	if (!file || file.length > MAX_FILE_NAME) return undefined;
	const procedure = buttonAssignment(at.procedure);
	if (procedure === null || procedure !== at.procedure) return undefined;
	if ([target, file, procedure].some((shown) => MISLEADING.test(shown))) return undefined;
	return { procedure, index: at.index, target, file, link };
}
