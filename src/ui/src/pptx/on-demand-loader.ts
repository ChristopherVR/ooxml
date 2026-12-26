/**
 * Loads the code of commands few people use (Convert to SmartArt, Draw Table and Eraser, Table
 * Effects, the Notes Page, PDF Options, Zoom, Photo Album, Reuse Slides, 3D Models, Object, Forms,
 * Cameo, Screenshot, Clear Recording, and recording the screen, the camera or the microphone) the first time one runs. They share one
 * module, so the second of them needs no further download. A failed download is never silent: the reader is told,
 * and Retry loads it again.
 *
 * @module on-demand-loader
 */
import { confirmDialog } from '../dialog/message-dialogs';

type OnDemandModule = typeof import('./on-demand');

let loaded: OnDemandModule | undefined;
let loading: Promise<OnDemandModule> | undefined;

/** Where the module comes from; a test replaces `load` to make a download fail. */
export const onDemandSource = { load: (): Promise<OnDemandModule> => import('./on-demand') };

/** The module, once it has loaded. */
export const onDemand = (): OnDemandModule | undefined => loaded;

/** Load the module, or join the load that is running. A failed load is forgotten. */
export function loadOnDemand(): Promise<OnDemandModule> {
	return (loading ??= onDemandSource.load().then(
		(module) => (loaded = module),
		(error: unknown) => {
			loading = undefined;
			throw error;
		},
	));
}

/** Forget the module, so a test can load it as a new page would. */
export function resetOnDemand(): void {
	loaded = undefined;
	loading = undefined;
}

export interface CommandLoadContext {
	/** The dialog mounts where this element's theme applies. */
	host: Element;
	/** The command's own name, translated. */
	title: string;
	/** Translates a key; the key itself or nothing when the dictionary misses it. */
	translate: ((key: string) => string | undefined) | undefined;
	/** Aborted when the command is no longer wanted: the load gives nothing and asks nothing. */
	signal?: AbortSignal;
}

/** Run `load`, offering Retry for as long as it fails; `undefined` when the reader gives up. */
export async function loadForCommand<T>(
	load: () => Promise<T>,
	{ host, title, translate, signal }: CommandLoadContext,
): Promise<T | undefined> {
	const text = (key: string, fallback: string) => {
		const value = translate?.(key);
		return value && value !== key ? value : fallback;
	};
	for (;;) {
		try {
			const code = await load();
			return signal?.aborted ? undefined : code;
		} catch {
			if (signal?.aborted) return undefined;
			const retry = await confirmDialog({
				title,
				message: text(
					'pptx.common.loadFailed',
					'This part of the editor could not be loaded. Check your network connection, then retry.',
				),
				confirmLabel: text('pptx.collaboration.retry', 'Retry'),
				cancelLabel: text('pptx.common.cancel', 'Cancel'),
				host,
				...(signal && { signal }),
			});
			if (!retry) return undefined;
		}
	}
}
