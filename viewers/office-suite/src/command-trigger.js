import { task } from './ui.js';
import { icon } from './icons.js';

const modalOpen = () =>
	document.querySelector('dialog:modal, office-ui-cloud-link, office-ui-options-dialog[open]');

// Leave shortcuts claimed by an editor (including the drawing editor's own search) alone.
export function commandShortcut(event) {
	return (
		event.altKey &&
		!event.ctrlKey &&
		!event.metaKey &&
		!event.shiftKey &&
		!event.defaultPrevented &&
		!event.isComposing &&
		!event.repeat &&
		event.key.toLowerCase() === 'q' &&
		!event.getModifierState('AltGraph') &&
		!event
			.composedPath()
			.some((node) =>
				node.matches?.(
					'dialog, [aria-modal="true"], [role="menu"], [role="combobox"][aria-expanded="true"], office-ui-dialog[open]',
				),
			)
	);
}

export function commandTrigger(launcher, commands) {
	const button = document.createElement('button');
	button.className = 'find-command';
	button.setAttribute('aria-keyshortcuts', 'Alt+Q');
	button.setAttribute('aria-haspopup', 'dialog');
	button.innerHTML = `${icon('search')}<span>Find a command</span><kbd aria-hidden="true">Alt+Q</kbd>`;
	const open = () =>
		task(async () => {
			const { findCommand } = await import('./commands.js');
			if (!modalOpen()) findCommand(commands);
		});
	button.onclick = () => {
		// The invoker in the popover or drawer will be hidden when the dialog closes.
		launcher.focus();
		open();
	};
	window.addEventListener('keydown', (event) => {
		if (!commandShortcut(event) || modalOpen()) return;
		event.preventDefault();
		open();
	});
	return button;
}
