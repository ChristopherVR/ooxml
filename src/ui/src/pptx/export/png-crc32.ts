import { crc32 as register } from 'ooxml-core/digest';

/** CRC-32 checksum of `bytes`, as required by every PNG chunk trailer (`png-chunk-builder`). */
export const crc32 = (bytes: Uint8Array): number => ~register(bytes) >>> 0;
