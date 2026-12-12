export function restoreListFocus(trigger: EventTarget | null): void {
	if (!(trigger instanceof HTMLElement)) return;
	const row = trigger.closest('li');
	const previous = row?.previousElementSibling;
	const list = trigger.closest('section');
	// Wait for Lit to reuse the row position and for any confirmation dialog to release focus.
	requestAnimationFrame(() => {
		const remaining = row?.isConnected ? row : previous;
		(remaining?.querySelector('button') ?? list?.querySelector('h1'))?.focus();
	});
}
