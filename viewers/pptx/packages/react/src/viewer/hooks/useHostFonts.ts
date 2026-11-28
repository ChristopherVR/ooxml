/**
 * useHostFonts: the host `fonts` prop, over the shared `createPptxHostFonts`.
 *
 * One controller per mounted viewer, created in a mount effect (React StrictMode runs the mount
 * twice, and a disposed controller cannot be reused, so each mount makes its own) and disposed on
 * unmount, which removes the faces it added. The option is applied in an effect declared after
 * the mount one, so a caller that runs this hook before its deck-load effect has the faces
 * registering before the load starts; the load then waits for `ready` (`prepareDeckWebfonts`'s
 * `hostFonts`) before the deck is shown. An equal list is ignored by the controller, so a host
 * passing a new array each render registers nothing again.
 *
 * The controller is read through a ref at use time (load, PDF export), so a StrictMode remount
 * never leaves a disposed one in a closure.
 */
import { createPptxHostFonts } from 'ooxml-ui/pptx';
import type { HostFontsOption, PptxHostFonts } from 'ooxml-ui/pptx';
import { useEffect, useRef, useState } from 'react';
import type { RefObject } from 'react';

import { glyphOutlineFontCache } from '../utils/glyph-outline-cache';

/** Stable empty family list, so a viewer without host fonts never re-renders its pickers. */
const NO_FAMILIES: readonly string[] = [];

export interface HostFontsBinding {
	/** The live controller (null before the mount effect and after unmount). */
	hostFontsRef: RefObject<PptxHostFonts | null>;
	/** Families the host fonts registered and loaded, for the font pickers. */
	families: readonly string[];
}

/** Apply the host `fonts` prop to the viewer's document (see the module comment). */
export function useHostFonts(
	fonts: HostFontsOption,
	rootRef?: RefObject<HTMLElement | null>,
): HostFontsBinding {
	const hostFontsRef = useRef<PptxHostFonts | null>(null);
	const [families, setFamilies] = useState<readonly string[]>(NO_FAMILIES);
	const rootRefRef = useRef(rootRef);
	rootRefRef.current = rootRef;

	useEffect(() => {
		const controller = createPptxHostFonts({
			target: () =>
				rootRefRef.current?.current?.ownerDocument?.fonts ??
				(typeof document === 'undefined' ? undefined : document.fonts),
			outlineCache: glyphOutlineFontCache,
			onChange: (next) => setFamilies(next.length ? [...next] : NO_FAMILIES),
		});
		hostFontsRef.current = controller;
		return () => {
			controller.dispose();
			if (hostFontsRef.current === controller) {
				hostFontsRef.current = null;
			}
		};
	}, []);

	useEffect(() => {
		void hostFontsRef.current?.update(fonts);
	}, [fonts]);

	return { hostFontsRef, families };
}
