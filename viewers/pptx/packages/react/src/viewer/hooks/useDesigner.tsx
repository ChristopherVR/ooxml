/**
 * Design > Designer: gives the shared controller (`createDesignerController` in `ooxml-ui/pptx`)
 * this viewer's slide, and the Design tab the controller.
 */
import { createDesignerController } from 'ooxml-ui/pptx';
import type { DesignerController, DesignerHost, DesignerState, DesignerView } from 'ooxml-ui/pptx';
import React, { createContext, useContext, useEffect, useMemo, useRef, useState } from 'react';

import { useCollaboration } from '../components/collaboration';
import { useController } from './useController';
import type { ElementOperations } from './useElementOperations';

export interface UseDesignerInput {
	view: Omit<DesignerView, 'isShared'>;
	rootRef: React.RefObject<HTMLElement | null>;
	options: ReturnType<DesignerHost['options']>;
	locale: string;
	translate: (key: string) => string;
	ops: Pick<ElementOperations, 'clearSelection' | 'updateActiveElements'>;
	markDirty: () => void;
	/** The Format pane (Comments is a tab of it) and the Selection pane. */
	panes: readonly [open: boolean, setOpen: (isOpen: boolean) => void][];
}

interface DesignerLink {
	controller: DesignerController;
	/** Whether someone else is on the slide; known only inside the collaboration session. */
	isSharedRef: React.RefObject<boolean>;
}

const DesignerContext = /* @__PURE__ */ createContext<DesignerLink | null>(null);
/** A Design tab outside of a viewer. */
const none = { getSnapshot: () => undefined, subscribe: () => () => {} };

export function useDesigner(input: UseDesignerInput): DesignerLink {
	const latest = useRef(input);
	latest.current = input;
	const isSharedRef = useRef(false);
	const [controller] = useState(() =>
		createDesignerController({
			root: () => latest.current.rootRef.current,
			view: () => ({ ...latest.current.view, isShared: isSharedRef.current }),
			options: () => latest.current.options,
			locale: () => latest.current.locale,
			translate: (key) => latest.current.translate(key),
			apply(slideId, elements) {
				const { view, ops, markDirty } = latest.current;
				if (view.slide?.id !== slideId) {
					return;
				}
				ops.updateActiveElements(() => elements);
				ops.clearSelection();
				markDirty();
			},
			panes: input.panes.map((_, index) => ({
				isOpen: () => latest.current.panes[index]?.[0] ?? false,
				setOpen: (isOpen) => latest.current.panes[index]?.[1](isOpen),
			})),
		}),
	);
	useEffect(() => controller.sync());
	useEffect(() => controller.dispose, [controller]);
	return useMemo(() => ({ controller, isSharedRef }), [controller]);
}

/** Goes inside the collaboration session, around the ribbon. */
export function DesignerProvider({
	designer,
	activeSlideIndex,
	children,
}: {
	designer: DesignerLink;
	activeSlideIndex: number;
	children: React.ReactNode;
}): React.ReactElement {
	const isShared =
		useCollaboration()?.remoteUsers.some((user) => user.activeSlideIndex === activeSlideIndex) ??
		false;
	useEffect(() => {
		designer.isSharedRef.current = isShared;
		designer.controller.sync();
	}, [designer, isShared]);
	return <DesignerContext.Provider value={designer}>{children}</DesignerContext.Provider>;
}

/** For the command: whether the pane is open (undefined without a viewer), and what a click does. */
export function useDesignerCommand(): { isOpen: boolean | undefined; toggle?: () => void } {
	const controller = useContext(DesignerContext)?.controller;
	const state = useController<DesignerState | undefined>(controller ?? none);
	return { isOpen: state?.isOpen, ...(controller && { toggle: controller.toggle }) };
}
