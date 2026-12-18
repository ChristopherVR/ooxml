// The same small page in every framework: a viewer that can be hidden, the collaboration and
// assistant hooks beside it, and an optional defaults provider above both. The vanilla and
// web component pages have no provider, as there is no tree.
import { act, createElement, StrictMode, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import { createApp, defineComponent, h, nextTick, shallowRef } from 'vue';
import { createComponent as solid, createSignal, mergeProps, Show } from 'solid-js';
import { render } from 'solid-js/web';
import { mount, tick, unmount } from 'svelte';
import '@angular/compiler';
import { createApplication } from '@angular/platform-browser';
import {
	Component,
	createComponent as createAngular,
	provideZonelessChangeDetection,
	signal,
	ViewChild,
	viewChild,
	type Provider,
} from '@angular/core';
import type {
	AssistantCommands,
	AssistantState,
	EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import type {
	CollaborationCommands,
	EditorCollaborationState,
} from 'ooxml-ui/bindings/collaboration';
import type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
import { registerVisioViewer, type VisioCollaborationOptions } from 'ooxml-ui/visio';
import * as angular from '../src/angular';
import type { ViewerHandle, ViewerProps } from '../src/common';
import * as react from '../src/react';
import * as solidApi from '../src/solid';
import * as vanilla from '../src/vanilla';
import * as vue from '../src/vue';
import FeaturesHarness from './FeaturesHarness.svelte';

export interface PageConfig {
	/** Default true. */
	show?: boolean;
	props?: ViewerProps;
	/** Given at mount: the page has a provider, whose values later updates change. */
	defaults?: OfficeDefaults;
	assistant?: EditorAssistantOptions;
}
type Sharing = CollaborationCommands<VisioCollaborationOptions>;
export interface FeaturePage extends Sharing, Omit<AssistantCommands, 'describe'> {
	sharing(): EditorCollaborationState;
	assistant(): AssistantState;
	update(config: PageConfig): Promise<void>;
	/** Runs what changes state outside a framework event (React wants `act` around it). */
	run<T>(work: () => T | Promise<T>): Promise<T>;
	destroy(): Promise<void>;
}
type MountPage = (host: HTMLElement, config: PageConfig) => Promise<FeaturePage>;

/** The commands and state readers of hooks that return `{ state, ...commands }`. */
function commands(
	sharing: Sharing & { state: unknown },
	assistant: AssistantCommands & { state: unknown },
) {
	const { join, leave, reconnect } = sharing;
	const { call, approve, reject } = assistant;
	return { join, leave, reconnect, call, approve, reject };
}
const direct = async <T>(work: () => T | Promise<T>) => work();

const mountReact: MountPage = async (host, initial) => {
	let sharing!: ReturnType<typeof react.useVisioCollaboration>;
	let assistant!: ReturnType<typeof react.useVisioAssistant>;
	function Page({ config }: { config: PageConfig }) {
		const viewer = useRef<ViewerHandle>(null);
		sharing = react.useVisioCollaboration(viewer);
		assistant = react.useVisioAssistant(viewer, config.assistant);
		return config.show === false
			? null
			: createElement(react.VisioViewer, { ...config.props, ref: viewer });
	}
	const provided = initial.defaults !== undefined;
	const draw = (config: PageConfig) => {
		const page = createElement(Page, { config });
		return createElement(
			StrictMode,
			null,
			provided ? createElement(react.OfficeDefaultsProvider, config.defaults, page) : page,
		);
	};
	const root = createRoot(host);
	const update = (config: PageConfig) => act(async () => root.render(draw(config)));
	await update(initial);
	return {
		...commands({ ...sharing, state: 0 }, { ...assistant, state: 0 }),
		sharing: () => sharing,
		assistant: () => assistant,
		update,
		async run(work) {
			let result!: Awaited<ReturnType<typeof work>>;
			await act(async () => void (result = (await work()) as typeof result));
			return result;
		},
		destroy: () => act(async () => root.unmount()),
	};
};

const mountVue: MountPage = async (host, initial) => {
	const config = shallowRef(initial);
	let sharing!: ReturnType<typeof vue.useVisioCollaboration>;
	let assistant!: ReturnType<typeof vue.useVisioAssistant>;
	const Page = defineComponent({
		setup() {
			const viewer = shallowRef<ViewerHandle | null>(null);
			sharing = vue.useVisioCollaboration(viewer);
			assistant = vue.useVisioAssistant(viewer, () => config.value.assistant ?? {});
			return () =>
				config.value.show === false
					? null
					: h(vue.VisioViewer, { ...(config.value.props as object), ref: viewer });
		},
	});
	const provided = initial.defaults !== undefined;
	const app = createApp({
		render: () =>
			provided
				? h(
						vue.OfficeDefaultsProvider,
						{ ...(config.value.defaults as object) },
						{ default: () => h(Page) },
					)
				: h(Page),
	});
	app.mount(host);
	await nextTick();
	return {
		...commands(sharing, assistant),
		sharing: () => sharing.state.value,
		assistant: () => assistant.state.value,
		async update(next) {
			config.value = next;
			await nextTick();
		},
		run: direct,
		destroy: async () => app.unmount(),
	};
};

const mountSolid: MountPage = async (host, initial) => {
	const [config, setConfig] = createSignal(initial);
	let sharing!: ReturnType<typeof solidApi.createVisioCollaboration>;
	let assistant!: ReturnType<typeof solidApi.createVisioAssistant>;
	function Page() {
		const [viewer, setViewer] = createSignal<ViewerHandle>();
		sharing = solidApi.createVisioCollaboration(viewer);
		assistant = solidApi.createVisioAssistant(viewer, () => config().assistant ?? {});
		return solid(Show, {
			keyed: true,
			get when() {
				return config().show !== false;
			},
			get children() {
				return solid(
					solidApi.VisioViewer,
					mergeProps(() => config().props ?? {}, { viewerRef: setViewer }),
				);
			},
		});
	}
	const dispose = render(
		() =>
			initial.defaults === undefined
				? solid(Page, {})
				: solid(
						solidApi.OfficeDefaultsProvider,
						mergeProps(() => config().defaults ?? {}, {
							get children() {
								return solid(Page, {});
							},
						}),
					),
		host,
	);
	return {
		...commands(sharing, assistant),
		sharing: () => sharing.state(),
		assistant: () => assistant.state(),
		update: async (next) => void setConfig(next),
		run: direct,
		destroy: async () => dispose(),
	};
};

const mountSvelte: MountPage = async (host, initial) => {
	const component = mount(FeaturesHarness, { target: host, props: { initial } });
	await tick();
	const { sharing, assistant } = component.hooks();
	return {
		...commands(sharing, assistant),
		sharing: () => sharing.state,
		assistant: () => assistant.state,
		async update(next) {
			component.update(next);
			await tick();
		},
		run: direct,
		destroy: async () => void (await unmount(component)),
	};
};

const INPUTS = ['document', 'collaboration', 'theme', 'themeColors', 'locale'] as const;
/** A host template around either Angular component. */
const angularPage =
	(
		viewerType: typeof angular.VisioViewerComponent | typeof angular.VisioViewerSignalsComponent,
		selector: string,
	): MountPage =>
	async (host, initial) => {
		const config = signal(initial);
		const providers: Provider[] = initial.defaults
			? [angular.provideOfficeDefaults(() => config().defaults ?? {})]
			: [];
		const bound = INPUTS.map((name) => `[${name}]="config().props?.${name}"`).join(' ');
		@Component({
			selector: 'feature-page',
			standalone: true,
			imports: [viewerType],
			providers,
			template: `@if (config().show !== false) {
				<${selector} ${bound} />
			}`,
		})
		class Page {
			readonly config = config;
			// What Angular's compiler adds for a signal query; these tests compile at run time.
			@ViewChild(viewerType, { isSignal: true } as never)
			readonly viewer = viewChild<unknown>(viewerType as never);
			readonly sharing = angular.injectVisioCollaboration(this.viewer);
			readonly assistant = angular.injectVisioAssistant(
				this.viewer,
				() => config().assistant ?? {},
			);
		}
		const app = await createApplication({ providers: [provideZonelessChangeDetection()] });
		const page = createAngular(Page, { environmentInjector: app.injector, hostElement: host });
		app.attachView(page.hostView);
		const settle = async () => {
			app.tick();
			await app.whenStable();
		};
		await settle();
		const { sharing, assistant } = page.instance;
		return {
			...commands(sharing, assistant),
			sharing: () => sharing.state(),
			assistant: () => assistant.state(),
			async update(next) {
				config.set(next);
				await settle();
			},
			run: direct,
			async destroy() {
				page.destroy();
				app.destroy();
			},
		};
	};

/** The controllers without a framework, over whatever `open` puts on the page. */
const plainPage =
	(open: (host: HTMLElement, props: ViewerProps) => PlainViewer): MountPage =>
	async (host, initial) => {
		const sharing = vanilla.createVisioCollaboration();
		const assistant = vanilla.createVisioAssistant(initial.assistant);
		let viewer: PlainViewer | undefined;
		const update = async (config: PageConfig) => {
			if (config.show === false) {
				// A bare element has no binding to say it is going.
				if (viewer?.target instanceof HTMLElement) sharing.follow(null);
				viewer?.destroy();
				viewer = undefined;
			} else if (viewer) viewer.update(config.props ?? {});
			else viewer = open(host, config.props ?? {});
			assistant.update(config.assistant ?? {});
			sharing.follow(viewer?.target);
			assistant.follow(viewer?.target);
		};
		await update(initial);
		return {
			...commands({ ...sharing, state: 0 }, { ...assistant, state: 0 }),
			sharing: sharing.getSnapshot,
			assistant: assistant.getSnapshot,
			update,
			run: direct,
			async destroy() {
				sharing.release();
				assistant.release();
				viewer?.destroy();
			},
		};
	};
interface PlainViewer {
	target: unknown;
	update(props: ViewerProps): void;
	destroy(): void;
}

/** Every framework with a component tree, so with a defaults provider. */
export const frameworkPages: Record<string, MountPage> = {
	react: mountReact,
	vue: mountVue,
	solid: mountSolid,
	svelte: mountSvelte,
	angular: angularPage(angular.VisioViewerComponent, 'visio-viewer-host'),
	'angular signals': angularPage(angular.VisioViewerSignalsComponent, 'visio-viewer-signals'),
};
export const allPages: Record<string, MountPage> = {
	...frameworkPages,
	vanilla: plainPage((host, props) => {
		const viewer = vanilla.createVisioViewer(host, props as vanilla.VisioViewerOptions);
		return {
			target: viewer,
			update: (next) => viewer.update(next as vanilla.VisioViewerOptions),
			destroy: () => viewer.destroy(),
		};
	}),
	'web component': plainPage((host, props) => {
		registerVisioViewer();
		const element = document.createElement('visio-viewer');
		Object.assign(element, props);
		host.append(element);
		return {
			target: element,
			update: (next) => void Object.assign(element, next),
			destroy() {
				element.destroy();
				element.remove();
			},
		};
	}),
};
