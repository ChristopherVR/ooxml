const UTF8_KEEP_BOM = new TextDecoder('utf-8', { ignoreBOM: true });

export function decodeUtf8KeepingBom(bytes: Uint8Array): string {
	return UTF8_KEEP_BOM.decode(bytes);
}
