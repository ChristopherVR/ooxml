const ACTIVITY_KEYS = {
	unread: 'u',
	mentions: 'm',
	readAll: 'k',
} as const;

type ActivityShortcut = keyof typeof ACTIVITY_KEYS;

export const COMPOSE_SHORTCUT_LABEL = 'Alt+Shift+R';

type WorkspaceShortcut = 'search' | 'compose';

export function activityShortcutLabel(action: ActivityShortcut): string {
	return `Control+Alt+${ACTIVITY_KEYS[action].toUpperCase()}`;
}

/** Only global message search can leave a text field. */
export function allowsTeamsShortcut(event: KeyboardEvent, shortcut?: WorkspaceShortcut): boolean {
	const compose = shortcut === 'compose';
	return !(
		event.defaultPrevented ||
		event.isComposing ||
		event.getModifierState('AltGraph') ||
		event.ctrlKey === compose ||
		!event.altKey ||
		event.shiftKey !== compose ||
		event.metaKey ||
		(shortcut ? event.key.toLowerCase() !== (compose ? 'r' : 'e') : event.repeat) ||
		event
			.composedPath()
			.some(
				(node) =>
					node instanceof HTMLElement &&
					(node.matches('dialog, [role="dialog"], [role="alertdialog"]') ||
						(shortcut !== 'search' &&
							(node.isContentEditable ||
								node.matches('input, textarea, select, [role="textbox"]')))),
			)
	);
}

export function activityShortcut(event: KeyboardEvent): ActivityShortcut | undefined {
	if (!allowsTeamsShortcut(event)) return undefined;

	switch (event.key.toLowerCase()) {
		case ACTIVITY_KEYS.unread:
			return 'unread';
		case ACTIVITY_KEYS.mentions:
			return 'mentions';
		case ACTIVITY_KEYS.readAll:
			return 'readAll';
	}
	return undefined;
}
