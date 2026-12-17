import {
	CUSTOM_ELEMENTS_SCHEMA,
	Component,
	ElementRef,
	ViewChild,
	input,
	output,
	signal,
	type AfterViewInit,
	type OnChanges,
	type OnDestroy,
} from '@angular/core';
import type { TeamsServerConfig } from 'ooxml-core/teams';
import {
	angularSignalOptions,
	createBindingController,
	followStore,
	installHandle,
} from 'ooxml-ui/bindings';
import {
	TEAMS_CONTRACT,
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
	type TeamsSessionDetail,
	type TeamsState,
	type TeamsStatusDetail,
} from 'teams-viewer';

export type {
	TeamsBlockKind,
	TeamsBlockOptions,
	TeamsBlockSource,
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

/**
 * `<teams-workspace workspaceId="acme" userName="Ada" [config]="cfg" (openFile)="..." />`, with
 * signal inputs and outputs (the template API is the same as with `@Input`/`@Output`). The
 * component is the `TeamsHandle` (`viewChild(TeamsWorkspaceComponent)`: `client`, `getState`,
 * `subscribe`, `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`;
 * `handle` is the same as one object), and `state` is a signal that follows the workspace on
 * screen, across the clients it starts.
 */
@Component({
	selector: 'teams-workspace',
	standalone: true,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	template: `<div #host style="display:contents"></div>`,
	styles: [':host { display: block; height: 100%; }'],
})
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export class TeamsWorkspaceComponent implements AfterViewInit, OnChanges, OnDestroy {
	readonly workspaceId = input<string>();
	readonly userName = input<string>();
	readonly userId = input<string>();
	/** Display language: de, es, fr, zh-CN or en (the default). */
	readonly locale = input<string>();
	readonly config = input<TeamsServerConfig | null>();
	readonly uploadFile = input<FileUploader>();
	readonly openers = input<FileOpeners>();
	readonly embeds = input<FileEmbeds>();
	/** Classes for the inner <teams-app> (a plain `class` attribute styles the host element). */
	readonly className = input<string>();
	readonly ready = output<{ user: { id: string; name: string } }>();
	/**
	 * Angular outputs carry one value, so this emits `{ detail, event }` where the other bindings
	 * call `onOpenFile(detail, event)`. Call `event.preventDefault()` to take over opening a file.
	 */
	readonly openFile = output<{ detail: OpenFileDetail; event: CustomEvent<OpenFileDetail> }>();
	readonly configChange = output<{ config: TeamsServerConfig }>();
	/** A client started or stopped: `{ client }`. */
	readonly clientChange = output<TeamsClientChangeDetail>();
	/** The connection status changed: `{ status, mode }`. */
	readonly statusChange = output<TeamsStatusDetail>();
	/** A client could not start, or its connection failed: `{ kind, error }`. */
	readonly error = output<TeamsErrorDetail>();
	readonly signedIn = output<TeamsSessionDetail>();
	readonly signedOut = output<TeamsSessionDetail>();
	readonly sessionEnded = output<TeamsSessionDetail>();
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
	/** The workspace state on screen (`null` before mount and while no client runs). */
	readonly state = signal<TeamsState | null>(null);
	private readonly stopState = followStore(this.controller.state, (value) =>
		this.state.set(value ?? null),
	);

	private options(): TeamsElementProps {
		const options: TeamsElementProps = angularSignalOptions<TeamsElementProps>(
			TEAMS_CONTRACT,
			this,
			[],
			{ onOpenFile: (detail, event) => this.openFile.emit({ detail, event }) },
		);
		const className = this.className();
		return className ? { ...options, className } : options;
	}
	ngAfterViewInit(): void {
		this.controller.mount(this.host.nativeElement, this.options());
	}
	ngOnChanges(): void {
		this.controller.update(this.options());
	}
	ngOnDestroy(): void {
		this.stopState();
		this.controller.destroy();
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

export * from './service';
export * from './blocks';
