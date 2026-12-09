const ACTIVITY_KEYS = {
	unread: 'u',
	mentions: 'm',
	readAll: 'k',
} as const;

type ActivityShortcut = keyof typeof ACTIVITY_KEYS;

export function activityShortcutLabel(action: ActivityShortcut): string {
	return `Control+Alt+${ACTIVITY_KEYS[action].toUpperCase()}`;
}

export function activityShortcut(event: KeyboardEvent): ActivityShortcut | undefined {
	if (
		event.defaultPrevented ||
		event.repeat ||
		event.isComposing ||
		event.getModifierState('AltGraph') ||
		!event.ctrlKey ||
		!event.altKey ||
		event.shiftKey ||
		event.metaKey ||
		event
			.composedPath()
			.some(
				(node) =>
					node instanceof HTMLElement &&
					(node.isContentEditable ||
						node.matches('input, textarea, select, [role="textbox"], dialog, [role="dialog"]')),
			)
	)
		return undefined;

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
