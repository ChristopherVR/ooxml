import { html } from 'lit';
import { repeat } from 'lit/directives/repeat.js';
import {
	type MeetingView,
	type Occurrence,
	addDays,
	dayKey,
	localZone,
	occurrencesBetween,
	startOfDay,
} from 'ooxml-core/teams';
import { definer } from '../registry';
import { TeamsElement, formatMeetingTimes, withStyles } from './base';
import { icon } from './icons';
import css from './calendar-agenda.css?raw';

const HORIZON_DAYS = 14;
const AGENDA_REFRESH_MS = 60_000;
const JOIN_WINDOW_MS = 15 * 60_000;

/**
 * The Calendar app's side list: meetings in the next two weeks grouped by day, each with its time
 * and a Join button once it is near or live. Properties: `meetings`, `zone`, `now` (the clock, for
 * tests). Emits `office-agenda-open` `{ meetingId, start, recurrenceId? }`, `office-agenda-join` `{ meetingId }`
 * and `office-agenda-new` `{}`.
 */
export class OfficeUiCalendarAgenda extends TeamsElement {
	static override styles = withStyles(css);
	static override properties = {
		meetings: { attribute: false },
		zone: { type: String },
		now: { type: Number },
	};
	declare meetings: MeetingView[];
	declare zone: string;
	declare now: number;
	private refreshTimer: ReturnType<typeof setInterval> | undefined;

	constructor() {
		super();
		this.meetings = [];
		this.zone = localZone();
		this.now = 0;
	}

	override connectedCallback(): void {
		super.connectedCallback();
		this.requestUpdate();
		// The join window and agenda expiry depend on time even if the store is unchanged.
		this.refreshTimer = setInterval(() => {
			if (!this.now) this.requestUpdate();
		}, AGENDA_REFRESH_MS);
	}

	override disconnectedCallback(): void {
		clearInterval(this.refreshTimer);
		super.disconnectedCallback();
	}

	protected override render() {
		const now = this.now || Date.now();
		const from = startOfDay(now, this.zone);
		const to = addDays(from, HORIZON_DAYS, this.zone);
		const rows = this.meetings
			.flatMap((m) => occurrencesBetween(m, from, to).map((o) => ({ o, m })))
			.filter(({ o }) => o.end > now)
			.sort((a, b) => a.o.start - b.o.start);
		const groups = new Map<string, { label: string; rows: typeof rows }>();
		for (const row of rows) {
			const key = dayKey(row.o.start, this.zone);
			let group = groups.get(key);
			if (!group) {
				const label = new Intl.DateTimeFormat(this.i18n.intl, {
					weekday: 'long',
					month: 'short',
					day: 'numeric',
					timeZone: this.zone,
				}).format(row.o.start);
				groups.set(
					key,
					(group = {
						label:
							key === dayKey(now, this.zone) ? this.t('agenda.todayDate', { date: label }) : label,
						rows: [],
					}),
				);
			}
			group.rows.push(row);
		}
		return html`
			<header>
				<h2>${this.t('calendar.title')}</h2>
				<button
					class="new"
					type="button"
					title=${this.t('calendar.newMeeting')}
					aria-label=${this.t('calendar.newMeeting')}
					@click=${() => this.fire('office-agenda-new', {})}
				>
					${icon('plus')}
				</button>
			</header>
			${
				groups.size === 0
					? html`<p class="empty">${this.t('agenda.empty')}</p>`
					: repeat(
							groups,
							([day]) => day,
							([, g]) =>
								html`<section>
									<h3>${g.label}</h3>
									<ul>
										${repeat(
											g.rows,
											({ o }) => o.key,
											({ o, m }) => this.row(o, m, now),
										)}
									</ul>
								</section>`,
						)
			}
		`;
	}

	private row(o: Occurrence, m: MeetingView, now: number) {
		const title = o.title ?? m.title;
		const time = formatMeetingTimes(o.start, o.end, this.locale, this.zone).join(' - ');
		const joinable = m.live || (o.start - now <= JOIN_WINDOW_MS && o.end > now);
		return html`<li>
			<button
				type="button"
				class="row"
				data-live=${String(m.live)}
				aria-label=${`${title}, ${time}`}
				@click=${() => this.fire('office-agenda-open', { meetingId: m.id, start: o.start, ...(o.recurrenceId !== undefined ? { recurrenceId: o.recurrenceId } : {}) })}
			>
				<span class="time">${time}</span>
				<span class="title">${title}</span>
				<span class="who">${m.mine ? this.t('agenda.youOrganized') : m.organizerName}</span>
			</button>
			${
				joinable
					? html`<button
							type="button"
							class="join"
							aria-label=${`${this.t('agenda.join', { title })}, ${time}`}
							@click=${() => this.fire('office-agenda-join', { meetingId: m.id })}
						>
							${this.t(m.live ? 'call.joinNow' : 'call.join')}
						</button>`
					: ''
			}
		</li>`;
	}
}

export const defineCalendarAgenda = definer(
	'office-ui-calendar-agenda',
	() => OfficeUiCalendarAgenda,
);
