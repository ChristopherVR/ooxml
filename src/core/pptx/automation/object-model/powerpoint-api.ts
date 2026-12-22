/** The object a host hands to a script as `PowerPoint`, and what it says it supports. */
import * as enums from './enums';
import { unsupported } from './errors';
import type { RequestContext } from './request-context';
import { strictObject } from './runtime/strict-object';
import type { PresentationSession } from './session';

export interface PowerPointHost {
	/** Opens a presentation in a new window, from Base64 or empty. */
	createPresentation?: ((base64File?: string) => Promise<void>) | undefined;
}

/**
 * The highest `PowerPointApi` set that is covered in full. All members of 1.2 to 1.4 exist, but
 * `insertSlidesFromBase64` (1.2) refuses decks of another slide size, with embedded fonts or with
 * custom table styles, and sets build on each other. Raise this with the tests that prove it.
 */
const HIGHEST_SET = 1;

export interface PowerPointApi extends Readonly<typeof enums> {
	run<T>(batch: (context: RequestContext) => T | Promise<T>): Promise<T>;
	createPresentation(base64File?: string): Promise<void>;
	/**
	 * Whether a requirement set is covered in full. 1.1 is `createPresentation`, so a host that
	 * does not open presentations covers none. Members of later sets work without their set being
	 * claimed; call them and handle `NotSupported`.
	 */
	isSetSupported(name: string, minVersion?: string): boolean;
}

export function createPowerPointApi(
	session: PresentationSession,
	host: PowerPointHost = {},
): PowerPointApi {
	const { createPresentation } = host;
	return strictObject('PowerPoint', {
		...enums,
		run: <T>(batch: (context: RequestContext) => T | Promise<T>) => session.run(batch),
		createPresentation: async (base64File?: string) => {
			if (!createPresentation)
				throw unsupported('PowerPoint.createPresentation is not supported by this host');
			await createPresentation(base64File);
		},
		isSetSupported: (name: string, minVersion = '1.1') => {
			const version = /^1\.(\d+)$/u.exec(minVersion)?.[1];
			return (
				createPresentation !== undefined &&
				name.toLowerCase() === 'powerpointapi' &&
				version !== undefined &&
				Number(version) >= 1 &&
				Number(version) <= HIGHEST_SET
			);
		},
	});
}
