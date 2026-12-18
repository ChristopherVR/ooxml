import {
	CUSTOM_ELEMENTS_SCHEMA,
	Component,
	ElementRef,
	EventEmitter,
	Input,
	Output,
	ViewChild,
	signal,
	type AfterViewInit,
	type OnChanges,
	type OnDestroy,
} from '@angular/core';
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { angularOutputs, installHandle } from 'ooxml-ui/bindings';
import {
	TEAMS_CONTRACT,
	TEAMS_HANDLE,
	TEAMS_HANDLE_OPTIONS,
	bindTeams,
	defineTeamsApp,
	pickTeamsProps,
	teamsHandle,
	type FileEmbeds,
	type FileOpeners,
	type FileUploader,
	type OpenFileDetail,
	type TeamsApp,
	type TeamsBinding,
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
 * `<teams-workspace workspaceId="acme" userName="Ada" [config]="cfg" (openFile)="..." />`. The
 * component is the `TeamsHandle` (`@ViewChild(TeamsWorkspaceComponent)`: `client`, `getState`,
 * `subscribe`, `selectChannel`, `send`, `startCall`, `connect`, `disconnect`, `focus`, `element`),
 * and `state` is an Angular signal that follows the workspace on screen.
 */
@Component({
	selector: 'teams-workspace',
	standalone: true,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	template: `<teams-app #host style="display:block;height:100%"></teams-app>`,
	styles: [':host { display: block; height: 100%; }'],
})
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- members come from installHandle.
export class TeamsWorkspaceComponent implements AfterViewInit, OnChanges, OnDestroy {
	@Input() workspaceId?: string;
	@Input() userName?: string;
	@Input() userId?: string;
	/** Display language: de, es, fr, zh-CN or en (the default). */
	@Input() locale?: string;
	@Input() config?: TeamsServerConfig | null;
	@Input() uploadFile?: FileUploader;
	@Input() openers?: FileOpeners;
	@Input() embeds?: FileEmbeds;
	/** Classes for the inner <teams-app> (a plain `class` attribute styles the host element). */
	@Input() className?: string;
	@Output() ready = new EventEmitter<{ user: { id: string; name: string } }>();
	/**
	 * Angular outputs carry one value, so this emits `{ detail, event }` where the other bindings
	 * call `onOpenFile(detail, event)`. Call `event.preventDefault()` to take over opening a file.
	 */
	@Output() openFile = new EventEmitter<{
		detail: OpenFileDetail;
		event: CustomEvent<OpenFileDetail>;
	}>();
	@Output() configChange = new EventEmitter<{ config: TeamsServerConfig }>();
	/** A client started or stopped: `{ client }`. */
	@Output() clientChange = new EventEmitter<TeamsClientChangeDetail>();
	/** The connection status changed: `{ status, mode }`. */
	@Output() statusChange = new EventEmitter<TeamsStatusDetail>();
	/** A client could not start, or its connection failed: `{ kind, error }`. */
	@Output() error = new EventEmitter<TeamsErrorDetail>();
	@Output() signedIn = new EventEmitter<TeamsSessionDetail>();
	@Output() signedOut = new EventEmitter<TeamsSessionDetail>();
	@Output() sessionEnded = new EventEmitter<TeamsSessionDetail>();
	@ViewChild('host', { static: true }) host!: ElementRef<TeamsApp>;

	/** The workspace state on screen (`null` before mount and while no client runs). */
	readonly state = signal<TeamsState | null>(null);

	private binding: TeamsBinding | undefined;
	/** @internal The handle members once mounted; read by the installed handle. */
	mounted: TeamsHandle | undefined;
	private stopState: (() => void) | undefined;

	private current(): TeamsElementProps {
		return {
			...pickTeamsProps(this),
			...angularOutputs<TeamsElementProps>(TEAMS_CONTRACT, this, [], {
				onOpenFile: (detail, event) => this.openFile.emit({ detail, event }),
			}),
		};
	}
	private sync(): void {
		this.binding?.update(this.current());
	}
	ngAfterViewInit(): void {
		defineTeamsApp();
		const el = this.host.nativeElement;
		this.binding = bindTeams(el, () => this.current());
		this.mounted = teamsHandle(el);
		this.stopState = el.subscribeState(() => this.state.set(el.getState()));
		this.sync();
		this.state.set(el.getState());
	}
	ngOnChanges(): void {
		if (this.host) this.sync();
	}
	ngOnDestroy(): void {
		this.stopState?.();
		this.binding?.destroy();
		this.mounted = undefined;
	}
}

// The handle members live on the prototype and read the mounted element (see `TEAMS_HANDLE`).
// oxlint-disable-next-line typescript/no-unsafe-declaration-merging -- see the class above.
export interface TeamsWorkspaceComponent extends TeamsHandle {}
installHandle(
	TeamsWorkspaceComponent.prototype,
	TEAMS_HANDLE,
	(self) => self.mounted,
	TEAMS_HANDLE_OPTIONS,
);

export * from './service';
export * from './blocks';
