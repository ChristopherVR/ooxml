import { createDesignerController } from 'ooxml-ui/pptx';
import type { DesignerController, DesignerHost } from 'ooxml-ui/pptx';
import { computed, inject, onScopeDispose, provide, watchEffect } from 'vue';
import type { ComputedRef, InjectionKey } from 'vue';

import { useController } from './useController';

const DesignerKey: InjectionKey<DesignerController> = Symbol('pptx-designer');

/**
 * Design > Designer: gives the shared controller this viewer's slide, and the Design tab the
 * controller. The accessors of `host` are read in an effect, so the pane follows what they read.
 */
export function provideDesigner(host: DesignerHost): void {
	const controller = createDesignerController(host);
	const state = useController(controller);
	watchEffect(
		() => {
			if (state.value.isOpen) {
				controller.sync();
			}
		},
		{ flush: 'post' },
	);
	onScopeDispose(() => controller.dispose());
	provide(DesignerKey, controller);
}

/** For the command: whether the pane is open (undefined without a viewer), and what a click does. */
export function useDesignerCommand(): {
	isOpen: ComputedRef<boolean | undefined>;
	toggle: () => void;
} {
	const controller = inject(DesignerKey, undefined);
	const state = controller && useController(controller);
	return { isOpen: computed(() => state?.value.isOpen), toggle: () => controller?.toggle() };
}
