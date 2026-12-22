/**
 * options-ribbon-pane.component.ts: Options > Customize Ribbon pane (Angular
 * port of React's `settings/OptionsRibbonPane.tsx`).
 *
 * The shared customizer for PowerPoint's tabs, and the keyboard-shortcut reference list that backs
 * the tab's `shortcutReference` special section.
 */
import {
	ChangeDetectionStrategy,
	Component,
	computed,
	inject,
	input,
	output,
	CUSTOM_ELEMENTS_SCHEMA,
} from '@angular/core';
import { TranslatePipe, TranslateService } from '@ngx-translate/core';
import { buildRibbonCustomizerState, SHORTCUT_REFERENCE_ITEMS } from 'ooxml-ui/pptx';
import type {
	RibbonLayout,
	RibbonLayoutChangeEvent,
	ViewerOptions,
	ToolbarActionId,
} from 'ooxml-ui/pptx';

import { translationsSignal } from './translations-signal';

@Component({
	selector: 'pptx-options-ribbon-pane',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	schemas: [CUSTOM_ELEMENTS_SCHEMA],
	imports: [TranslatePipe],
	template: `
		<div class="pptx-ng-options-ribbon">
			<section>
				<h3>{{ 'pptx.options.ribbon.tabsTitle' | translate }}</h3>
				<pptx-ui-ribbon-customizer
					[state]="customizer()"
					(office-ribbon-layout)="onLayout($event)"
				></pptx-ui-ribbon-customizer>
			</section>

			<section>
				<h3>{{ 'pptx.settings.keyboardShortcuts' | translate }}</h3>
				@for (item of shortcuts; track item.actionKey; let even = $even) {
					<div class="pptx-ng-options-shortcut" [class.is-alt]="even">
						<span>{{ item.actionKey | translate }}</span>
						<kbd>{{ item.shortcut }}</kbd>
					</div>
				}
			</section>
		</div>
	`,
	styles: [
		`
			.pptx-ng-options-ribbon {
				display: flex;
				flex-direction: column;
				gap: 16px;
			}
			.pptx-ng-options-ribbon h3 {
				margin: 0 0 4px;
				padding-bottom: 4px;
				border-bottom: 1px solid var(--pptx-border);
				color: var(--pptx-muted-foreground);
				font-size: 11px;
				font-weight: 600;
				letter-spacing: 0.04em;
				text-transform: uppercase;
			}
			.pptx-ng-options-shortcut {
				display: flex;
				align-items: center;
				justify-content: space-between;
				gap: 12px;
				padding: 6px 10px;
				border-radius: 4px;
				font-size: 12px;
			}
			.pptx-ng-options-shortcut.is-alt {
				background: var(--pptx-muted);
			}
			.pptx-ng-options-shortcut kbd {
				color: var(--pptx-muted-foreground);
				font:
					11px ui-monospace,
					monospace;
				white-space: nowrap;
			}
		`,
	],
})
export class OptionsRibbonPaneComponent {
	private readonly translate = inject(TranslateService);
	/** Re-read the tab names when the language or its dictionary changes. */
	private readonly translations = translationsSignal(this.translate);

	readonly options = input.required<ViewerOptions>();
	/** The host's hidden actions: Customize Ribbon leaves the tabs among them out. */
	readonly hiddenActions = input<readonly ToolbarActionId[]>([]);
	readonly layoutChange = output<RibbonLayout>();

	protected readonly shortcuts = SHORTCUT_REFERENCE_ITEMS;
	protected readonly customizer = computed(() => {
		this.translations();
		return buildRibbonCustomizerState(
			this.options().ribbon,
			(key) => this.translate.instant(key) as string,
			this.hiddenActions(),
		);
	});

	protected onLayout(event: Event): void {
		this.layoutChange.emit((event as RibbonLayoutChangeEvent).detail.layout);
	}
}
