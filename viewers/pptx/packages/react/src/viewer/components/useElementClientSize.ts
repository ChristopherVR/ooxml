/**
 * The client size of an element, now and on every resize, through the shared
 * `observeViewportClientSize`. Returns the size and a callback ref to put on the
 * element; `{ width: 0, height: 0 }` while it is not mounted. Measured in a
 * layout effect, so the first paint already uses the real size.
 */
import { observeViewportClientSize } from 'ooxml-ui/pptx';
import type { ViewportClientSize } from 'ooxml-ui/pptx';
import { useState } from 'react';

import { useIsomorphicLayoutEffect } from '../hooks/useIsomorphicLayoutEffect';

const UNMEASURED: ViewportClientSize = { width: 0, height: 0 };

export function useElementClientSize(): [ViewportClientSize, (node: HTMLElement | null) => void] {
	const [node, setNode] = useState<HTMLElement | null>(null);
	const [size, setSize] = useState<ViewportClientSize>(UNMEASURED);
	useIsomorphicLayoutEffect(() => {
		if (!node) {
			setSize(UNMEASURED);
			return undefined;
		}
		return observeViewportClientSize(node, (next) => {
			setSize((prev) => (prev.width === next.width && prev.height === next.height ? prev : next));
		});
	}, [node]);
	return [size, setNode];
}
