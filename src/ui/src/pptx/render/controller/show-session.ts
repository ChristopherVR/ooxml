/**
 * One thing at a time that goes on beside a slide show, from its first dialog to its last: a
 * rehearsal with the coach, or a recording. Its code loads when it first starts.
 *
 * @module render/controller/show-session
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { loadForCommand } from '../../on-demand-loader';

export interface ShowSessionHost {
	/** The viewer's root element, which the dialogs open in. */
	root(): HTMLElement | null;
	slides(): readonly PptxSlide[];
	translate(key: string): string;
}

export interface ShowSession<T> {
	/** Opens the first dialog; nothing listens before the user starts there. */
	start(how: T): void;
	/** The viewer is gone: the microphone is let go. */
	dispose(): void;
}

export function createShowSession<T, Code>(
	host: ShowSessionHost,
	/** The key of the command's name. */
	title: string,
	mayStart: () => boolean,
	load: () => Promise<Code>,
	run: (code: Code, root: HTMLElement, signal: AbortSignal, how: T) => Promise<void>,
): ShowSession<T> {
	let current: AbortController | undefined;
	const follow = async (root: HTMLElement, { signal }: AbortController, how: T): Promise<void> => {
		const code = await loadForCommand(load, {
			host: root,
			title: host.translate(title),
			translate: (key) => host.translate(key),
			signal,
		});
		if (code) await run(code, root, signal, how);
	};
	return {
		start(how) {
			const root = host.root();
			if (current || !root || !host.slides().length || !mayStart()) return;
			const own = (current = new AbortController());
			void follow(root, own, how).finally(() => {
				own.abort();
				if (current === own) current = undefined;
			});
		},
		dispose() {
			current?.abort();
			current = undefined;
		},
	};
}
