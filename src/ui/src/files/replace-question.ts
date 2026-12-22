/** What a product's File > Open needs to know of the document another file would replace. */
export interface ReplaceableDocument {
	/** Whether replacing it now would lose something. */
	mayLose(): boolean;
	/** Differs after an edit and after another file opened. */
	version(): string;
	/** The product's question; true to go on. */
	ask(): Promise<boolean>;
}

/**
 * Asks before the user chooses another file. Undefined when they keep the document; else a check to
 * run once the file is there, which asks again only about what came after the first answer.
 */
export async function questionBeforeChoosing(
	document: ReplaceableDocument,
): Promise<(() => Promise<boolean>) | undefined> {
	const mayReplace = async () => !document.mayLose() || document.ask();
	const asked = document.mayLose();
	if (!(await mayReplace())) return undefined;
	const answered = document.version();
	return async () => (asked && document.version() === answered) || mayReplace();
}
