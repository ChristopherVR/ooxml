// @vitest-environment jsdom
import { StrictMode, act, createElement, createRef, type RefObject } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot, createSignal } from 'solid-js';
import { createApp, h, nextTick, ref, type ShallowRef } from 'vue';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { BindingContract } from './index';
import { bindElement } from './index';
import { createReactBinding, useBindingState } from './react';
import { createBindingState, createSolidBinding } from './solid';
import { defineVueBinding, useBindingState as useVueBindingState } from './vue';

// One element with a `dirty` state and the standard lifecycle slots, mounted by each factory.
interface DemoState {
	dirty: boolean;
}
interface DemoHandle {
	readonly element: HTMLElement;
	readonly dirty: boolean;
}
interface DemoOptions {
	onReady?: ((handle: DemoHandle) => void) | undefined;
	onDirtyChange?: ((dirty: boolean) => void) | undefined;
}
const CONTRACT: BindingContract<HTMLElement, object, DemoHandle, string, string, DemoState> = {
	props: {},
	events: {},
	handle: { element: 'get', dirty: { fallback: false } },
	state: {
		read: (element) => ({ dirty: element.hasAttribute('dirty') }),
		events: ['dirty-change'],
	},
	lifecycle: {
		onReady: 'mount',
		onDirtyChange: { event: 'dirty-change', args: (event) => [event.detail.dirty] },
	},
};

const destroyed = vi.fn();
function mountDemo(host: HTMLElement, initial: DemoOptions) {
	const element = host.ownerDocument.createElement('demo-state');
	let options = initial;
	const bound = bindElement(element, CONTRACT, () => options);
	host.append(element);
	return {
		element,
		get dirty() {
			return element.hasAttribute('dirty');
		},
		update(next: DemoOptions) {
			options = next;
		},
		destroy() {
			destroyed();
			bound.unlisten();
			element.remove();
		},
	};
}
function setDirty(dirty: boolean): void {
	const element = document.querySelector('demo-state') as HTMLElement;
	element.toggleAttribute('dirty', dirty);
	element.dispatchEvent(new CustomEvent('dirty-change', { detail: { dirty } }));
}

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
beforeEach(() => {
	reactAct.IS_REACT_ACT_ENVIRONMENT = true;
	destroyed.mockClear();
});
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
const newHost = () => document.body.appendChild(document.createElement('div'));

describe('React useBindingState', () => {
	const Demo = createReactBinding<DemoOptions, DemoHandle>({
		displayName: 'Demo',
		handle: CONTRACT.handle,
		mount: mountDemo,
		contract: CONTRACT,
	});
	it('follows the state through StrictMode double mount, calls onReady and cleans up', () => {
		const seen: (boolean | undefined)[] = [];
		const onReady = vi.fn();
		const onDirtyChange = vi.fn();
		function App({ handle }: { handle: RefObject<DemoHandle | null> }) {
			const state = useBindingState<DemoState>(handle);
			seen.push(state?.dirty);
			return createElement(Demo, { ref: handle, onReady, onDirtyChange });
		}
		const handle = createRef<DemoHandle>();
		const root = createRoot(newHost());
		act(() => root.render(createElement(StrictMode, null, createElement(App, { handle }))));
		// StrictMode mounted, destroyed and mounted again: one element is left.
		expect(destroyed).toHaveBeenCalledOnce();
		expect(document.querySelectorAll('demo-state')).toHaveLength(1);
		expect(onReady).toHaveBeenLastCalledWith(handle.current);
		expect(seen.at(-1)).toBe(false);
		act(() => setDirty(true));
		expect(seen.at(-1)).toBe(true);
		expect(handle.current!.dirty).toBe(true);
		expect(onDirtyChange).toHaveBeenCalledExactlyOnceWith(true);
		act(() => root.unmount());
		expect(destroyed).toHaveBeenCalledTimes(2);
	});
});

describe('Vue useBindingState', () => {
	const Demo = defineVueBinding({
		name: 'Demo',
		props: {},
		contract: CONTRACT,
		handle: CONTRACT.handle,
		mount: mountDemo,
	});
	it('emits the lifecycle slots and mirrors the state into a shallowRef', async () => {
		expect(Demo.emits).toEqual(['ready', 'dirtyChange']);
		const editor = ref<DemoHandle>();
		const onDirtyChange = vi.fn();
		const onReady = vi.fn();
		const show = ref(true);
		let state!: Readonly<ShallowRef<DemoState | null>>;
		const app = createApp({
			setup() {
				state = useVueBindingState<DemoState>(editor);
				return () => (show.value ? h(Demo, { ref: editor, onDirtyChange, onReady }) : null);
			},
		});
		app.mount(newHost());
		await nextTick();
		expect(onReady).toHaveBeenCalledOnce();
		expect(state.value).toEqual({ dirty: false });
		setDirty(true);
		expect(state.value).toEqual({ dirty: true });
		expect(editor.value!.dirty).toBe(true);
		expect(onDirtyChange).toHaveBeenCalledWith(true);
		show.value = false;
		await nextTick();
		expect(destroyed).toHaveBeenCalledOnce();
		expect(state.value).toBeNull();
		app.unmount();
	});
});

describe('Solid createBindingState', () => {
	const Demo = createSolidBinding<
		DemoOptions & { class?: string; editorRef?: (handle: DemoHandle) => void },
		DemoHandle,
		DemoOptions
	>({
		handle: CONTRACT.handle,
		mount: mountDemo,
		options: (props) => ({ onReady: props.onReady, onDirtyChange: props.onDirtyChange }),
		contract: CONTRACT,
	});
	it('follows the state, and the handle reads its fallback after cleanup', () => {
		let handle: DemoHandle | undefined;
		let state!: () => DemoState | null;
		let dispose!: () => void;
		const onReady = vi.fn();
		createSolidRoot((stop) => {
			dispose = stop;
			const [current, setCurrent] = createSignal<DemoHandle>();
			state = createBindingState<DemoState>(current);
			document.body.append(
				Demo({ onReady, editorRef: (value) => setCurrent(() => (handle = value)) }),
			);
		});
		expect(onReady).toHaveBeenCalledWith(handle);
		expect(state()).toEqual({ dirty: false });
		setDirty(true);
		expect(state()).toEqual({ dirty: true });
		expect(handle!.dirty).toBe(true);
		dispose();
		expect(destroyed).toHaveBeenCalledOnce();
		expect(handle!.dirty).toBe(false);
		expect(() => handle!.element).toThrow('Editor is not mounted');
	});
});
