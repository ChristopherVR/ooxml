const ACTIVITY_KEYS = {
	unread: 'u',
	mentions: 'm',
	readAll: 'k',
} as const;

type ActivityShortcut = keyof typeof ACTIVITY_KEYS;

export function activityShortcutLabel(action: ActivityShortcut): string {
	return `Control+Alt+${ACTIVITY_KEYS[action].toUpperCase()}`;
}

/** Workspace shortcuts share one chord; only global navigation can leave an editor. */
export function allowsTeamsShortcut(event: KeyboardEvent, globalKey?: string): boolean {
	return !(
		event.defaultPrevented ||
		event.isComposing ||
		event.getModifierState('AltGraph') ||
		!event.ctrlKey ||
		!event.altKey ||
		event.shiftKey ||
		event.metaKey ||
		(globalKey ? event.key.toLowerCase() !== globalKey : event.repeat) ||
		event
			.composedPath()
			.some(
				(node) =>
					node instanceof HTMLElement &&
					(node.matches('dialog, [role="dialog"]') ||
						(!globalKey &&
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
