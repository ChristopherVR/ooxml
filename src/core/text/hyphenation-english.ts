import { ENGLISH_PATTERNS } from './hyphenation-english-patterns';
import { liangDictionary } from './hyphenation-liang';

/** US English Liang patterns (LibreOffice `hyph_en_US.dic`) for lower-case ASCII words. */
export const americanEnglishHyphenation = liangDictionary(ENGLISH_PATTERNS, /^[a-z]+$/u);
