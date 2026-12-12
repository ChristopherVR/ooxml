import type { DocumentStorage } from 'ooxml-core/embedding';
import { hostRecoveryStore } from './autosave-host-store';

/** Browser acknowledgements survive reloads when session storage is available. */
const AUTOSAVE_RECOVERY_ACKNOWLEDGEMENTS_KEY = 'pptx-viewer-autosave-recovery-acknowledgements';

type AutosaveRecoveryAcknowledgement = readonly [filePath: string, timestamp: number];

// Separate host stores can use identical document keys and timestamps.
const hostAcknowledgements = new WeakMap<object, Map<string, number>>();
let fallback: Map<string, number> | undefined;

function readAutosaveRecoveryAcknowledgements(
	storage?: DocumentStorage | null,
): Map<string, number> {
	const host = hostRecoveryStore(storage);
	if (host) return hostAcknowledgements.get(host) ?? new Map();
	if (fallback) return fallback;
	try {
		if (typeof sessionStorage === 'undefined') {
			return new Map();
		}
		const raw = sessionStorage.getItem(AUTOSAVE_RECOVERY_ACKNOWLEDGEMENTS_KEY);
		const parsed: unknown = raw ? JSON.parse(raw) : [];
		if (!Array.isArray(parsed)) {
			return new Map();
		}
		const entries = parsed.filter(
			(value): value is AutosaveRecoveryAcknowledgement =>
				Array.isArray(value) &&
				value.length === 2 &&
				typeof value[0] === 'string' &&
				typeof value[1] === 'number' &&
				Number.isFinite(value[1]),
		);
		return new Map(entries);
	} catch {
		return new Map();
	}
}

/** The exact snapshot this tab has already loaded for `filePath`, if any. */
export function getAcknowledgedAutosaveRecoveryTimestamp(
	filePath: string,
	storage?: DocumentStorage | null,
): number | undefined {
	return readAutosaveRecoveryAcknowledgements(storage).get(filePath);
}

function remember(acknowledgements: Map<string, number>, storage?: DocumentStorage | null): void {
	const host = hostRecoveryStore(storage);
	if (host) {
		hostAcknowledgements.set(host, acknowledgements);
		return;
	}
	try {
		if (acknowledgements.size === 0) {
			sessionStorage.removeItem(AUTOSAVE_RECOVERY_ACKNOWLEDGEMENTS_KEY);
		} else {
			sessionStorage.setItem(
				AUTOSAVE_RECOVERY_ACKNOWLEDGEMENTS_KEY,
				JSON.stringify([...acknowledgements]),
			);
		}
		fallback = undefined;
	} catch {
		// Keep both accepts and rollbacks when sessionStorage is unavailable or full.
		fallback = acknowledgements;
	}
}

/** Remember that this tab has loaded this exact snapshot without deleting it. */
export function acknowledgeAutosaveRecovery(
	record: { key: string; timestamp: number },
	storage?: DocumentStorage | null,
): void {
	if (!record.key || !Number.isFinite(record.timestamp)) return;
	const acknowledgements = readAutosaveRecoveryAcknowledgements(storage);
	acknowledgements.set(record.key, record.timestamp);
	remember(acknowledgements, storage);
}

/** Undo an acknowledgement when loading that exact snapshot failed. */
export function clearAutosaveRecoveryAcknowledgement(
	record: { key: string; timestamp: number },
	storage?: DocumentStorage | null,
): void {
	const acknowledgements = readAutosaveRecoveryAcknowledgements(storage);
	if (acknowledgements.get(record.key) !== record.timestamp) return;
	acknowledgements.delete(record.key);
	remember(acknowledgements, storage);
}
