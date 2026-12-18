// A minimal product for the binding feature tests: an element that keeps the embedding contract
// (collaboration, save and load, theme props) and the kit's controller and contract around it.
import type { CollaborationOptions, CollaborationState } from 'ooxml-core/collab/light';
import {
	bindElement,
	createBindingController,
	shallowEqual,
	type BindingContract,
	type BindingController,
	type MountedBinding,
} from '../index';

const OFF: CollaborationState = {
	active: false,
	roomId: undefined,
	status: 'off',
	synced: false,
	people: [],
};

export interface DemoEditorElement extends HTMLElement {
	theme?: string | undefined;
	themeColors?: object | undefined;
	locale?: string | undefined;
	collaboration: CollaborationOptions | null;
	readonly collaborationState: CollaborationState;
	stopCollaboration(): void;
	reconnectCollaboration(): void;
	reconnects: number;
	/** The wanted room (or one the user shared) opened. */
	openRoom(role?: CollaborationState['role']): void;
	announce(): void;
	fail(error: Error): void;
	readOnly: boolean;
	fileName: string;
	bytes: Uint8Array;
	loads: (string | undefined)[];
	saveBytes(): Uint8Array;
	load(bytes: Uint8Array, name?: string): void;
}

export function createDemoEditor(doc: Document = document): DemoEditorElement {
	const element = doc.createElement('demo-editor') as DemoEditorElement;
	let wanted: CollaborationOptions | null = null;
	let state = OFF;
	const announce = () =>
		element.dispatchEvent(new CustomEvent('collaboration-change', { detail: state }));
	const leave = () => {
		const active = state.active;
		state = OFF;
		if (active) announce();
	};
	Object.defineProperties(element, {
		collaboration: {
			get: () => wanted,
			set: (value: CollaborationOptions | null | undefined) => {
				if ((value ?? null) === wanted) return;
				wanted = value ?? null;
				leave();
			},
		},
		collaborationState: { get: () => ({ ...state }) },
	});
	return Object.assign(element, {
		reconnects: 0,
		readOnly: false,
		fileName: 'Book.xlsx',
		bytes: new Uint8Array(),
		loads: [],
		announce,
		openRoom(role?: CollaborationState['role']) {
			const person = { color: '#2563eb', clientId: 1, name: 'Ada', self: true };
			state = {
				active: true,
				roomId: wanted?.roomId ?? 'shared-by-user',
				status: 'connected',
				synced: true,
				...(role && { role }),
				people: [person, { ...person, clientId: 2, name: 'Grace', self: false }],
			};
			announce();
		},
		fail: (error: Error) =>
			void element.dispatchEvent(new CustomEvent('document-error', { detail: error })),
		stopCollaboration() {
			wanted = null;
			leave();
		},
		reconnectCollaboration: () => void element.reconnects++,
		saveBytes: () => element.bytes,
		load(bytes: Uint8Array, name?: string) {
			element.bytes = bytes;
			element.loads.push(name);
		},
	});
}

export interface DemoProps {
	theme?: 'light' | 'dark' | 'auto' | undefined;
	themeColors?: Record<string, string | undefined> | undefined;
	locale?: string | undefined;
	collaboration?: CollaborationOptions | null | undefined;
	className?: string | undefined;
	class?: string | undefined;
}
export interface DemoHandle {
	readonly element: DemoEditorElement;
}
export interface DemoBinding extends DemoHandle, MountedBinding<DemoProps> {}

export const DEMO_CONTRACT: BindingContract<
	DemoEditorElement,
	Pick<DemoProps, 'theme' | 'themeColors' | 'locale' | 'collaboration'>,
	DemoHandle,
	string,
	string,
	{ theme: string | undefined }
> = {
	props: {
		theme: { forward: 'changed', fallback: 'auto' },
		themeColors: { forward: 'defined', same: shallowEqual },
		locale: { forward: 'changed', fallback: 'en' },
		collaboration: { forward: 'changed', fallback: null, initial: null },
	},
	events: {},
	handle: { element: 'get' },
	state: { read: (element) => ({ theme: element.theme }) },
};

export function mountDemo(host: HTMLElement, initial: DemoProps): DemoBinding {
	const element = createDemoEditor(host.ownerDocument);
	const bound = bindElement(element, DEMO_CONTRACT, () => initial);
	bound.update(initial);
	host.append(element);
	return {
		element,
		update: (next) => bound.update(next),
		destroy() {
			bound.unlisten();
			element.remove();
		},
	};
}

export const demoEditor = (): BindingController<DemoProps, DemoBinding, DemoHandle> =>
	createBindingController<DemoProps, DemoHandle, DemoBinding, DemoEditorElement>({
		handle: DEMO_CONTRACT.handle,
		mount: mountDemo,
		contract: DEMO_CONTRACT,
	});

export const shownEditors = (): DemoEditorElement[] => [
	...document.querySelectorAll<DemoEditorElement>('demo-editor'),
];
