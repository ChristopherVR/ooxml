// Hard limits for reading untrusted mail. Every one is checked before the work it bounds, so a
// hostile message costs at most these amounts of time and memory.

export interface EmailLimits {
	/** Largest input file, in bytes. */
	maxInputBytes: number;
	/** Deepest nesting of multiparts and attached messages. */
	maxDepth: number;
	/** Most MIME parts (or `.msg` storages) in the whole message, attached messages included. */
	maxParts: number;
	/** Most attachments (inline pictures included), attached messages included. */
	maxAttachments: number;
	/** Most decoded bytes across all bodies and attachments. */
	maxDecodedBytes: number;
	/** Largest header section of one part, in bytes. */
	maxHeaderBytes: number;
	/** Most recipients (To, Cc and Bcc together) of one message. */
	maxRecipients: number;
	/** Largest decompressed RTF body ([MS-OXRTFCP] `rawSize`), in bytes. */
	maxRtfBytes: number;
}

export const DEFAULT_EMAIL_LIMITS: Readonly<EmailLimits> = Object.freeze({
	maxInputBytes: 128 * 1024 * 1024,
	maxDepth: 16,
	maxParts: 2_000,
	maxAttachments: 500,
	maxDecodedBytes: 256 * 1024 * 1024,
	maxHeaderBytes: 1024 * 1024,
	maxRecipients: 10_000,
	maxRtfBytes: 64 * 1024 * 1024,
});

export type EmailLimitCode =
	| 'input-size'
	| 'depth'
	| 'parts'
	| 'attachments'
	| 'decoded-size'
	| 'header-size'
	| 'recipients'
	| 'rtf-size';

/** Thrown when a message exceeds one of its `EmailLimits`. */
export class EmailLimitError extends Error {
	override readonly name = 'EmailLimitError';
	constructor(
		readonly code: EmailLimitCode,
		message: string,
	) {
		super(message);
	}
}

/** Thrown when the bytes are not a message of the requested format at all. */
export class EmailFormatError extends Error {
	override readonly name = 'EmailFormatError';
}

export interface EmailReadOptions {
	limits?: Partial<EmailLimits>;
}

/** Counts shared by one parse, attached messages included. */
export class EmailBudget {
	readonly limits: EmailLimits;
	#parts = 0;
	#attachments = 0;
	#decoded = 0;
	constructor(limits: Partial<EmailLimits> = {}) {
		const merged = { ...DEFAULT_EMAIL_LIMITS };
		for (const [key, value] of Object.entries(limits) as [keyof EmailLimits, number][])
			if (typeof value === 'number' && Number.isFinite(value) && value >= 0) merged[key] = value;
		this.limits = merged;
	}
	input(bytes: number): void {
		if (bytes > this.limits.maxInputBytes)
			throw new EmailLimitError(
				'input-size',
				`The message is ${bytes} bytes; the limit is ${this.limits.maxInputBytes}.`,
			);
	}
	depth(depth: number): void {
		if (depth > this.limits.maxDepth)
			throw new EmailLimitError(
				'depth',
				`The message nests deeper than ${this.limits.maxDepth} levels.`,
			);
	}
	part(): void {
		this.parts(1);
	}
	parts(count: number): void {
		this.#parts += count;
		if (this.#parts > this.limits.maxParts)
			throw new EmailLimitError(
				'parts',
				`The message has more than ${this.limits.maxParts} parts.`,
			);
	}
	attachment(): void {
		if (++this.#attachments > this.limits.maxAttachments)
			throw new EmailLimitError(
				'attachments',
				`The message has more than ${this.limits.maxAttachments} attachments.`,
			);
	}
	/** Reserve `bytes` of decoded output before producing it. */
	decoded(bytes: number): void {
		this.#decoded += bytes;
		if (this.#decoded > this.limits.maxDecodedBytes)
			throw new EmailLimitError(
				'decoded-size',
				`The message decodes to more than ${this.limits.maxDecodedBytes} bytes.`,
			);
	}
	header(bytes: number): void {
		if (bytes > this.limits.maxHeaderBytes)
			throw new EmailLimitError(
				'header-size',
				`A header section is larger than ${this.limits.maxHeaderBytes} bytes.`,
			);
	}
	recipients(count: number): void {
		if (count > this.limits.maxRecipients)
			throw new EmailLimitError(
				'recipients',
				`The message has more than ${this.limits.maxRecipients} recipients.`,
			);
	}
	rtf(bytes: number): void {
		if (bytes > this.limits.maxRtfBytes)
			throw new EmailLimitError(
				'rtf-size',
				`The RTF body declares ${bytes} bytes; the limit is ${this.limits.maxRtfBytes}.`,
			);
	}
}
