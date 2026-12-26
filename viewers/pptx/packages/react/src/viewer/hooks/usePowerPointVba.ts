import { mountPowerPointVba } from 'ooxml-ui/pptx';
import type { PptxHandler } from 'pptx-viewer-core';
import { useEffect, useRef, type RefObject } from 'react';

export function usePowerPointVba(
	root: RefObject<HTMLElement | null>,
	handler: RefObject<PptxHandler | null>,
	loaded: boolean,
	revision: number,
	options: Parameters<typeof mountPowerPointVba>[1],
) {
	const session = useRef<ReturnType<typeof mountPowerPointVba>>(undefined);
	const latest = useRef(options);
	latest.current = options;
	useEffect(() => {
		if (!root.current) return;
		const mounted = mountPowerPointVba(root.current, {
			name: () => latest.current.name(),
			locale: () => latest.current.locale(),
			readOnly: () => latest.current.readOnly(),
			slides: () => latest.current.slides(),
			editingText: () => !!latest.current.editingText?.(),
			updateElements: async (updates, mayCommit) => {
				const write = latest.current.updateElements;
				if (!write) throw new Error('The presentation is read-only.');
				await write(updates, mayCommit);
			},
			activeContent: () => latest.current.activeContent?.(),
			onChange: () => latest.current.onChange(),
		});
		session.current = mounted;
		return () => {
			mounted.dispose();
			session.current = undefined;
		};
	}, [root]);
	useEffect(() => {
		session.current?.document(loaded ? handler.current : null);
		// A completed load can replace the handler without replacing the viewer.
		// oxlint-disable-next-line react/exhaustive-effect-dependencies
	}, [handler, loaded, revision]);
}
