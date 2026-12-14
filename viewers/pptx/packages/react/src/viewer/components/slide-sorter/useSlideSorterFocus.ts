import { modalActiveElement } from 'ooxml-ui/pptx';
import { useRef } from 'react';
import type { RefObject } from 'react';

import { useIsomorphicLayoutEffect } from '../../hooks/useIsomorphicLayoutEffect';

export function useSlideSorterFocus(panelRef: RefObject<HTMLDivElement | null>) {
	const closeRef = useRef<HTMLButtonElement>(null);

	useIsomorphicLayoutEffect(() => {
		const panel = panelRef.current;
		const close = closeRef.current;
		if (!panel || !close) {
			return;
		}

		const doc = panel.ownerDocument;
		const root = panel.getRootNode();
		const opener = modalActiveElement(doc);
		close.focus({ preventScroll: true });

		return () => {
			const active = modalActiveElement(doc);
			const activeInRoot = root instanceof ShadowRoot ? root.activeElement : doc.activeElement;
			if (active && active !== doc.body && !panel.contains(activeInRoot)) {
				return;
			}
			if (
				opener instanceof HTMLElement &&
				opener !== doc.body &&
				opener.isConnected &&
				!opener.matches(':disabled,[aria-disabled="true"]')
			) {
				opener.focus({ preventScroll: true });
			}
		};
	}, [panelRef]);

	return closeRef;
}
