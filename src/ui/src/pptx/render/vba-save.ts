import type { DeckSaveOptions } from 'ooxml-core/pptx/editor/render/deck-save-encryption';

type MacroProject = {
	readonly macroEnabled: boolean;
	prepareSave(macroEnabled: boolean, recovery: boolean): Promise<Uint8Array | undefined>;
};

export const presentationProjects = new WeakMap<object, MacroProject>();
export const macroEnabledOutputs = new WeakSet<Uint8Array>();

export async function presentationMacroSave(
	handler: object,
	options: DeckSaveOptions | undefined,
	recovery: boolean,
): Promise<DeckSaveOptions | undefined> {
	const session = presentationProjects.get(handler);
	const format = recovery ? undefined : options?.outputFormat;
	if (!session || (format !== undefined && format !== 'pptm')) return options;
	const project = await session.prepareSave(session.macroEnabled || format === 'pptm', recovery);
	if (presentationProjects.get(handler) !== session)
		throw new Error('The presentation changed while preparing its VBA project.');
	return project
		? { ...options, outputFormat: 'pptm', vbaProject: project }
		: session.macroEnabled
			? { ...options, outputFormat: 'pptm' }
			: options;
}
