import type { DeckSaveOptions } from 'ooxml-core/pptx/editor/render/deck-save-encryption';
import type { PptxSaveFormat } from 'ooxml-core/pptx';
import { macrosIdle, writeBetweenMacros, type MacroRuns } from '../../vba/session/turns';

type MacroProject = MacroRuns & {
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

type OpenHandler = () => object | null | undefined;

const projectOf = (handler: OpenHandler): MacroProject | undefined => {
	const current = handler();
	return current ? presentationProjects.get(current) : undefined;
};
const sameProject = (handler: OpenHandler, project: MacroProject | undefined) => (): void => {
	if (projectOf(handler) !== project) throw new Error('The presentation changed during save.');
};

/** A macro of the open presentation runs and may have written only half of its changes. */
export function isPresentationMacroRunning(handler: object | null | undefined): boolean {
	return !!handler && presentationProjects.get(handler)?.whenIdle() !== undefined;
}

/**
 * What a save waits for before it notes which edits its bytes contain; undefined while no macro
 * runs. Rejects when another presentation was opened meanwhile. `handler` reads the open one.
 */
export function presentationMacrosIdle(handler: OpenHandler): Promise<void> | undefined {
	const project = projectOf(handler);
	return project && macrosIdle(project)?.then(sameProject(handler, project));
}

/**
 * Every write of the presentation goes through this. `write` runs between two macros, and again
 * when one ran meanwhile, so it must read the slides itself.
 */
export function writePresentation<T>(handler: OpenHandler, write: () => Promise<T>): Promise<T> {
	const project = projectOf(handler);
	return writeBetweenMacros(project, write, sameProject(handler, project));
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
