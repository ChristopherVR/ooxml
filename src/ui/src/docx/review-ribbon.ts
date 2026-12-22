import { normalizeReviewDisplay } from './editor-attributes';
import { launcher, menuSelect, tool } from './ribbon-parts';
import { createResolveMenu, createShowMarkupMenu } from './review-markup-controls';

const big = { large: true } as const;
function group(label: string, ...children: HTMLElement[]): HTMLElement {
	const el = document.createElement('div');
	el.className = 'ribbon-group';
	el.dataset.label = label;
	el.dataset.caption = label;
	el.setAttribute('role', 'group');
	el.setAttribute('aria-label', `${label} controls`);
	el.append(...children);
	return el;
}

/** Review tab's Track Changes / navigate-and-resolve / comments controls (see AGENTS.md hub-file rule). */
export function createReviewControls(): HTMLElement[] {
	const displayMode = menuSelect(
		'Display for review',
		'markup',
		[
			['all', 'All markup'],
			['simple', 'Simple markup'],
			['final', 'No markup'],
			['original', 'Original'],
		],
		(value) => ({ type: 'reviewDisplay', value: normalizeReviewDisplay(value) }),
	);
	displayMode.querySelector('select')?.setAttribute('data-review-display-control', '');

	const tracking = group(
		'Tracking',
		tool('Track changes', 'track', { type: 'review', key: 'trackChanges' }, big),
		displayMode,
		createShowMarkupMenu(),
	);
	tracking.append(launcher('Tracking options', { type: 'formatDialog', kind: 'tracking' }));
	const changes = group(
		'Changes',
		tool('Accept', 'accept', { type: 'review', key: 'acceptOne' }, big),
		tool('Reject', 'reject', { type: 'review', key: 'rejectOne' }, big),
		tool('Previous change', 'previous', { type: 'review', key: 'previous' }, big),
		tool('Next change', 'next', { type: 'review', key: 'next' }, big),
		tool('Accept all', 'acceptAll', { type: 'review', key: 'acceptAll' }, big),
		createResolveMenu('accept'),
		tool('Reject all', 'rejectAll', { type: 'review', key: 'rejectAll' }, big),
		createResolveMenu('reject'),
	);
	const comments = group(
		'Comments',
		tool('Add comment', 'comment', { type: 'comments', key: 'add' }, big),
		tool('Delete comment', 'deleteComment', { type: 'comments', key: 'delete' }, big),
		tool('Previous comment', 'previous', { type: 'comments', key: 'previous' }, big),
		tool('Next comment', 'next', { type: 'comments', key: 'next' }, big),
		tool('Comments', 'comments', { type: 'comments', key: 'toggle' }, big),
	);
	const protect = group(
		'Protect',
		tool('Restrict editing', 'protect', { type: 'formatDialog', kind: 'restrictEditing' }, big),
	);
	const compare = group(
		'Compare',
		tool('Compare', 'compare', { type: 'compareDocuments' }, big),
		tool('Combine', 'combine', { type: 'compareDocuments', combine: true }, big),
	);
	const ink = group('Ink', tool('Hide Ink', 'hideInk', { type: 'hideInk' }, big));
	return [tracking, changes, comments, compare, protect, ink];
}
