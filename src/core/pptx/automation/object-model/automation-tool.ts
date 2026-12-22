import type { z } from 'zod';

import { editTool } from '../../../automation/tools/define';
import type { AutomationEditTool } from '../../../automation/tools/types';
import { DECK_EDIT_EXTENSIONS } from '../catalogue/deck-tool';
import type { RequestContext } from './request-context';
import { runPowerPoint, type PresentationSessionOptions } from './session';

/**
 * An automation tool written against the object model. It registers like the built-in ones, so an
 * MCP server, the assistant and a host backend run it, and a live document gets the change as one
 * step with the same guards. The host writes `run`; a script is never evaluated here.
 */
export function objectModelTool<S extends z.ZodRawShape>(definition: {
	name: string;
	description: string;
	input: S;
	/** The report can carry text of the presentation. */
	returnsText?: boolean;
	run(
		context: RequestContext,
		params: z.infer<z.ZodObject<S>>,
	): Promise<Record<string, unknown> | void>;
	options?: PresentationSessionOptions;
}): AutomationEditTool {
	const { run, options, ...tool } = definition;
	return editTool({
		...tool,
		format: 'pptx',
		extensions: DECK_EDIT_EXTENSIONS,
		run: async (bytes, params) => {
			const edited = await runPowerPoint(bytes, (context) => run(context, params), options);
			return { ...edited.result, ...(edited.bytes && { bytes: edited.bytes }) };
		},
	});
}
