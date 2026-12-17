// @vitest-environment jsdom
import { StrictMode, act, createElement, createRef, type RefObject } from 'react';
import { createRoot } from 'react-dom/client';
import { createRoot as createSolidRoot, createSignal } from 'solid-js';
import { createApp, h, nextTick, ref, type ShallowRef } from 'vue';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { BindingContract } from './index';
import { attachState, bindElement, stateOf } from './index';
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

	it('keeps one subscription across re-renders and follows a replaced handle', () => {
		const storeFor = (dirty: boolean) => {
			const snapshot = { dirty };
			return { subscribe: vi.fn(() => () => {}), getSnapshot: () => snapshot };
		};
		const first = storeFor(false);
		const second = storeFor(true);
		const handle = { current: attachState({}, first) };
		let seen: DemoState | null = null;
		function App() {
			seen = useBindingState<DemoState>(handle);
			return null;
		}
		const root = createRoot(newHost());
		for (let tick = 0; tick < 4; tick++) act(() => root.render(createElement(App)));
		expect(seen).toEqual({ dirty: false });
		expect(first.subscribe).toHaveBeenCalledOnce();
		handle.current = attachState({}, second);
		act(() => root.render(createElement(App)));
		expect(seen).toEqual({ dirty: true });
		expect(second.subscribe).toHaveBeenCalledOnce();
		act(() => root.unmount());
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

	it('hands onReady the handle the template ref exposes, built with the handle options', async () => {
		const Strict = defineVueBinding({
			name: 'Strict',
			props: {},
			contract: CONTRACT,
			handle: CONTRACT.handle,
			handleOptions: { message: 'Demo is gone' },
			mount: mountDemo,
		});
		const editor = ref<DemoHandle>();
		let ready: DemoHandle | undefined;
		const show = ref(true);
		const app = createApp({
			setup: () => () =>
				show.value
					? h(Strict, { ref: editor, onReady: (value: DemoHandle) => (ready = value) })
					: null,
		});
		app.mount(newHost());
		await nextTick();
		const exposed = editor.value!;
		// Vue wraps what a component exposes in a proxy; the state store is the same object.
		expect(stateOf(ready)).toBe(stateOf(exposed));
		expect(ready!.element).toBe(exposed.element);
		show.value = false;
		await nextTick();
		expect(() => ready!.element).toThrow('Demo is gone');
		expect(() => exposed.element).toThrow('Demo is gone');
		app.unmount();
	});

	it('gives onReady a lenient handle by default, like the template ref', async () => {
		let ready: DemoHandle | undefined;
		const show = ref(true);
		const app = createApp({
			setup: () => () =>
				show.value ? h(Demo, { onReady: (value: DemoHandle) => (ready = value) }) : null,
		});
		app.mount(newHost());
		await nextTick();
		show.value = false;
		await nextTick();
		expect(ready!.element).toBeUndefined();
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
