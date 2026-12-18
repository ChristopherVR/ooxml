import {
	Directive,
	ElementRef,
	Input,
	inject,
	type OnChanges,
	type OnDestroy,
} from '@angular/core';
import {
	createTeamsBlocks,
	type TeamsBlockKind,
	type TeamsBlockOptions,
	type TeamsBlockSource,
	type TeamsBlocks,
} from 'teams-viewer/blocks';

/**
 * The standalone pieces of the app (channel list, messages, composer, pre-join, call controls,
 * call stage) over a client or a mounted `<teams-workspace>` (the component is the handle). Keep
 * the result in a field, call `setSource` once the source exists (`ngAfterViewInit` for a
 * `@ViewChild`) and `destroy()` in `ngOnDestroy`; place each block with the `teamsBlock` directive.
 */
export function createTeamsBuildingBlocks(
	source: TeamsBlockSource | null = null,
	options: TeamsBlockOptions = {},
): TeamsBlocks {
	return createTeamsBlocks(source, options);
}

/** `<div teamsBlock="channels" [teamsBlocks]="blocks"></div>`: one building block in the host. */
@Directive({ selector: '[teamsBlock]', standalone: true })
export class TeamsBlockDirective implements OnChanges, OnDestroy {
	@Input({ required: true }) teamsBlock!: TeamsBlockKind;
	@Input({ required: true }) teamsBlocks!: Pick<TeamsBlocks, 'mount'>;
	private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
	private release: (() => void) | undefined;

	ngOnChanges(): void {
		this.release?.();
		this.release = this.teamsBlocks?.mount(this.teamsBlock, this.host.nativeElement);
	}
	ngOnDestroy(): void {
		this.release?.();
		this.release = undefined;
	}
}
