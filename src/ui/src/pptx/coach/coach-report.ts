import { html, nothing } from 'lit';
import { styleMap } from 'lit/directives/style-map.js';

import { OfficeElement } from '../../base';
import { defineDialog } from '../../dialog/dialog';
import { defineDialogFooter } from '../../dialog/dialog-footer';
import { definer } from '../../registry';
import css from './coach-dialog.css?raw';
import { themedCoachStyles } from './coach-start';
import type { CoachText } from './coach-text';
import type { ReportSection } from './report-sections';

export interface CoachReportView {
	text: CoachText;
	sections: readonly ReportSection[];
}

/** The dialog after a rehearsal: `coach-again` and `coach-close`. */
export class PptxUiCoachReport extends OfficeElement {
	static override styles = themedCoachStyles(css);
	static override properties = { view: { attribute: false } };
	declare view: CoachReportView | undefined;

	constructor() {
		super();
		this.view = undefined;
	}

	private section({ id, heading, value, lines, items, bars }: ReportSection) {
		return html`<section aria-labelledby=${id} data-section=${id}>
			<h3 id=${id}>${heading}</h3>
			${value ? html`<p class="value">${value}</p>` : nothing}${lines.map(
				(line) => html`<p>${line}</p>`,
			)}${
				items?.length
					? html`<ul
							>${items.map((item) => html`<li>${item}</li>`)}</ul
						>`
					: nothing
			}
			${
				bars
					? html`<ol aria-label=${bars.label}
							>${bars.values.map(
								({ time, value: pace, share, isGood }) =>
									html`<li
										><span>${time}</span
										><span
											class=${isGood ? 'bar good' : 'bar'}
											style=${styleMap({ '--share': String(share) })}
										></span
										><span>${pace}</span></li
									>`,
							)}</ol
						>`
					: nothing
			}
		</section>`;
	}

	protected override render() {
		const { view } = this;
		if (!view) return nothing;
		const { text, sections } = view;
		return html`<office-ui-dialog
			open
			lang=${text.lang}
			heading=${text.t('report')}
			close-label=${text.t('close')}
			@office-dialog-close=${(event: Event) => {
				event.stopPropagation();
				this.fire('coach-close', undefined);
			}}
		>
			<div class="sections" tabindex="0" role="group" aria-label=${text.t('report')}
				><p class="note">${text.t('notKept')}</p>${sections.map((section) =>
					this.section(section),
				)}</div
			>
			<office-ui-dialog-footer
				slot="footer"
				.state=${{
					actions: [
						{ id: 'again', label: text.t('again') },
						{ id: 'close', label: text.t('close'), variant: 'primary' },
					],
				}}
				@office-dialog-footer-request=${(event: CustomEvent<{ id: string }>) =>
					this.fire(event.detail.id === 'again' ? 'coach-again' : 'coach-close', undefined)}
			></office-ui-dialog-footer>
		</office-ui-dialog>`;
	}
}

export const defineCoachReport = definer('pptx-ui-coach-report', () => PptxUiCoachReport, [
	defineDialog,
	defineDialogFooter,
]);
