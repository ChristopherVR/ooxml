import { $ } from './ui.js';

/**
 * One tooltip for the sidebar's icons: after a moment under a mouse, at once with keyboard focus.
 * Escape dismisses it, and the pointer can move onto it (WCAG 1.4.13). It repeats the button's
 * accessible name, so assistive technology skips it.
 */
export function mountTips(sidebar, label) {
	const tip = document.createElement('div');
	tip.className = 'sidebar-tip';
	tip.setAttribute('aria-hidden', 'true');
	tip.hidden = true;
	sidebar.append(tip);
	let timer;
	const hide = () => {
		clearTimeout(timer);
		tip.hidden = true;
	};
	const show = (item) => {
		const text = label(item);
		if (!text || !item.isConnected) return hide();
		tip.textContent = text;
		tip.hidden = false;
		const box = item.getBoundingClientRect();
		tip.style.top = `${Math.round(box.top + box.height / 2)}px`;
		tip.style.left = `${Math.round(sidebar.getBoundingClientRect().right)}px`;
	};
	const itemOf = (target) => (target instanceof Element ? target.closest('button, a') : null);
	sidebar.addEventListener('pointerover', (event) => {
		if (event.pointerType === 'touch' || tip.contains(event.target)) return;
		const item = itemOf(event.target);
		clearTimeout(timer);
		if (!item) hide();
		else if (tip.hidden) timer = setTimeout(show, 350, item);
		else show(item);
	});
	sidebar.addEventListener('pointerleave', hide);
	sidebar.addEventListener('focusin', (event) => {
		const item = itemOf(event.target);
		if (item?.matches(':focus-visible')) show(item);
	});
	sidebar.addEventListener('focusout', hide);
	sidebar.addEventListener('click', hide);
	$('rail').addEventListener('scroll', hide, { passive: true });
	document.addEventListener('keydown', (event) => {
		if (event.key === 'Escape') hide();
	});
	return { hide };
}
