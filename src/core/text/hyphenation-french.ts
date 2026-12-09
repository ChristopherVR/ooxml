import { FRENCH_PATTERNS } from './hyphenation-french-patterns';
import { liangDictionary } from './hyphenation-liang';

/**
 * French Liang patterns (hyph-utf8 `hyph-fr`) for lower-case words with French letters. A word
 * after an elision (« l'organisation ») is passed without its prefix by the caller.
 */
export const frenchHyphenation = liangDictionary(FRENCH_PATTERNS, /^[a-zàâäçéèêëîïôöùûüÿœæ]+$/u);
