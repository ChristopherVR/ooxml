import {
	CUSTOM_ELEMENTS_SCHEMA,
	Component,
	ElementRef,
	Input,
	Output,
	ViewChild,
	effect,
	input,
	output,
	signal,
	untracked,
	type AfterViewInit,
	type OnDestroy,
} from '@angular/core';
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
import {
	attachState,
	createBindingController,
	followStore,
	installHandle,
} from 'ooxml-ui/bindings';
import {
	angularSignalOptions,
	signalInputDecorator,
	signalOutputDecorator,
} from 'ooxml-ui/bindings/angular';
import {
	TEAMS_CONTRACT,
	TEAMS_DEFAULT_RULES,
	TEAMS_HANDLE,
	TEAMS_HANDLE_OPTIONS,
	mountTeamsElement,
	type FileEmbeds,
	type FileOpeners,
	type FileUploader,
	type MountedTeamsElement,
	type OpenFileDetail,
	type TeamsClientChangeDetail,
	type TeamsElementProps,
	type TeamsErrorDetail,
	type TeamsHandle,
	type TeamsProps,
	type TeamsSessionDetail,
	type TeamsState,
	type TeamsStatusDetail,
} from 'teams-viewer';
import { injectOfficeDefaults } from './features';

export type {
	TeamsClient,
	TeamsClientChangeDetail,
	TeamsClientOptions,
	TeamsErrorDetail,
	TeamsHandle,
	TeamsProps,
	TeamsState,
	TeamsStateSource,
	TeamsStatusDetail,
} from 'teams-viewer';
export type { TeamsBlockKind, TeamsBlockOptions, TeamsBlockSource } from 'teams-viewer/blocks';

/**
 * The metadata Angular's compiler adds for a signal `input()`. This package is built by Vite, not
 * ngtsc, so without the decorator Angular's runtime would not see the field as an input at all.
 */
const SignalInput = signalInputDecorator(Input);
const SignalOutput = signalOutputDecorator(Output);

/**
 * `<teams-workspace workspaceId="acme" userName="Ada" [config]="cfg" (openFile)="..." />`, with
 * signal inputs and outputs (the template API is the same as with `@Input`/`@Output`). The
 * component is the `TeamsHandle` (`viewChild(TeamsWorkspaceComponent)`: `client`, `getState`,
 * `subscribe`, `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`;
 * `handle` is the same as one object), and `state` is a read-only signal that follows the
 * workspace on screen, across the clients it starts. `provideOfficeDefaults` above supplies `locale`
 * and `theme` where the input is left out; Teams has no colour option, so it ignores `themeColors`.
 */
@Component({
	selector: 'teams-workspace',
	standalone: true,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	template: `<div #host style="display:contents"></div>`,
	styles: [':host { display: block; height: 100%; }'],
})
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export class TeamsWorkspaceComponent implements AfterViewInit, OnDestroy {
	@SignalInput() readonly workspaceId = input<string>();
	@SignalInput() readonly userName = input<string>();
	@SignalInput() readonly userId = input<string>();
	/** Display language: de, es, fr, zh-CN, ja, ko or en (the default). */
	@SignalInput() readonly locale = input<string>();
	/** Wins over the theme the person saved, which applies again once this is undefined. */
	@SignalInput() readonly theme = input<TeamsProps['theme']>();
	@SignalInput() readonly config = input<TeamsServerConfig | null>();
	@SignalInput() readonly uploadFile = input<FileUploader>();
	@SignalInput() readonly openers = input<FileOpeners>();
	@SignalInput() readonly embeds = input<FileEmbeds>();
	/** Classes for the inner <teams-app> (a plain `class` attribute styles the host element). */
	@SignalInput() readonly className = input<string>();
	/** The workspace is ready: the `teams-ready` detail, `{ user }` (not the handle). */
	@SignalOutput() readonly ready = output<{ user: { id: string; name: string } }>();
	/**
	 * Angular outputs carry one value, so this emits `{ detail, event }` where the other bindings
	 * call `onOpenFile(detail, event)`. Call `event.preventDefault()` to take over opening a file.
	 */
	@SignalOutput() readonly openFile = output<{
		detail: OpenFileDetail;
		event: CustomEvent<OpenFileDetail>;
	}>();
	@SignalOutput() readonly configChange = output<{ config: TeamsServerConfig }>();
	/** A client started or stopped: `{ client }`. */
	@SignalOutput() readonly clientChange = output<TeamsClientChangeDetail>();
	/** The connection status changed: `{ status, mode }`. */
	@SignalOutput() readonly statusChange = output<TeamsStatusDetail>();
	/** A client could not start, or its connection failed: `{ kind, error }`. */
	@SignalOutput() readonly error = output<TeamsErrorDetail>();
	@SignalOutput() readonly signedIn = output<TeamsSessionDetail>();
	@SignalOutput() readonly signedOut = output<TeamsSessionDetail>();
	@SignalOutput() readonly sessionEnded = output<TeamsSessionDetail>();
	@ViewChild('host', { static: true }) host!: ElementRef<HTMLDivElement>;

	/** @internal Mount, update and teardown, with the handle and the shared state store. */
	readonly controller = createBindingController<
		TeamsElementProps,
		TeamsHandle,
		MountedTeamsElement,
		unknown,
		TeamsState | null
	>({
		handle: TEAMS_HANDLE,
		handleOptions: TEAMS_HANDLE_OPTIONS,
		mount: (host, options) => mountTeamsElement(host, options),
		contract: TEAMS_CONTRACT,
	});
	/** The handle as one object (the component itself has the same members). */
	readonly handle: TeamsHandle = this.controller.handle;
	private readonly defaults = injectOfficeDefaults();
	private readonly workspaceState = signal<TeamsState | null>(null);
	/** The workspace state on screen (`null` before mount and while no client runs). */
	readonly state = this.workspaceState.asReadonly();
	private readonly stopState = followStore(this.controller.state, (value) =>
		this.workspaceState.set(value ?? null),
	);

	constructor() {
		// The component is the handle, so it carries the same store: `TeamsService.follow(this)` and
		// `teamsStateStore(this)` keep following it across remounts.
		attachState(this, this.controller.state);
		// Inputs and defaults are signals: one effect forwards every change once the view has mounted.
		effect(() => {
			const options = this.options();
			untracked(() => this.controller.update(options));
		});
	}
	private options(): TeamsElementProps {
		const options = resolveDefaults(
			angularSignalOptions<TeamsElementProps>(TEAMS_CONTRACT, this, [], {
				onOpenFile: (detail, event) => this.openFile.emit({ detail, event }),
			}),
			this.defaults(),
			TEAMS_DEFAULT_RULES,
		);
		const className = this.className();
		return className ? { ...options, className } : options;
	}
	ngAfterViewInit(): void {
		this.controller.mount(
			this.host.nativeElement,
			untracked(() => this.options()),
		);
	}
	ngOnDestroy(): void {
		this.controller.destroy();
		this.stopState();
		this.workspaceState.set(null);
	}
}

// The handle members live on the prototype and read the mounted binding (see `TEAMS_HANDLE`).
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the class above.
export interface TeamsWorkspaceComponent extends TeamsHandle {}
installHandle(
	TeamsWorkspaceComponent.prototype,
	TEAMS_HANDLE,
	(self) => self.controller.binding,
	TEAMS_HANDLE_OPTIONS,
);

export * from './features';
export * from './service';
export * from './blocks';
