import type { DeckSaveOptions } from 'ooxml-core/pptx/editor/render/deck-save-encryption';
import type { PptxSaveFormat } from 'ooxml-core/pptx';

type MacroProject = {
	readonly macroEnabled: boolean;
	readonly format?: PptxSaveFormat | undefined;
	readonly untrusted?: boolean;
	readonly copyOnly?: boolean;
	readonly hasProject?: boolean;
	readonly revision?: object;
	prepareSave(
		macroEnabled: boolean,
		recovery: boolean,
		extension: string,
	): Promise<
		| Uint8Array
		| { vbaProject: Uint8Array; vbaBindings: NonNullable<DeckSaveOptions['vbaBindings']> }
		| undefined
	>;
};

export const presentationProjects = new WeakMap<object, MacroProject>();
export const presentationOutputFormats = new WeakMap<Uint8Array, PptxSaveFormat>();
/** A macro-free export of a deck with VBA must leave the editable original open. */
export const presentationCopies = new WeakSet<Uint8Array>();

/** VBA edits do not replace slides. Include this identity alongside slide sources in snapshots. */
export function presentationVbaRevision(handler: object | null | undefined): object | undefined {
	return handler ? presentationProjects.get(handler)?.revision : undefined;
}

export async function presentationMacroSave(
	handler: object,
	options: DeckSaveOptions | undefined,
	recovery: boolean,
): Promise<DeckSaveOptions | undefined> {
	const session = presentationProjects.get(handler);
	const format = recovery ? undefined : options?.outputFormat;
	if (!session || (format !== undefined && !format.endsWith('m'))) return options;
	const source = session.format;
	const macroFormat =
		format ??
		(source?.endsWith('m')
			? source
			: source === 'ppsx'
				? 'ppsm'
				: source === 'potx'
					? 'potm'
					: 'pptm');
	const project = await session.prepareSave(
		session.macroEnabled || !!format,
		recovery,
		macroFormat,
	);
	if (presentationProjects.get(handler) !== session)
		throw new Error('The presentation changed while preparing its VBA project.');
	return project
		? {
				...options,
				outputFormat: macroFormat,
				...('vbaProject' in project ? project : { vbaProject: project }),
			}
		: session.macroEnabled || format
			? { ...options, outputFormat: macroFormat }
			: options;
}
