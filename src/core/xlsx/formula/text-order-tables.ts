// Tables of Excel's linguistic text order, measured with
// scripts/office/xlsx/record-xlsx-text-order-tables.ps1 (lists of single characters ordered by Excel's
// `<`, which Data > Sort and SORT() agree with). Code points in hex, in Excel's ascending order.

/**
 * The symbols and punctuation of ASCII, Latin-1, general punctuation, currency and CJK punctuation,
 * lowest first (the space is the lowest). Symbols outside this list sort after it, before digits.
 */
export const SYMBOL_ORDER_HEX = [
	'20 21 22 23 24 25 26 28 29 2a 2c 3001 2e 3002 2f 3a 3b 3f 40 5b 5c 5d 5e 5f 60 7b 7c',
	'7d 7e a1 a6 a8 af b4 b8 bf 2016 2017 2018 2019 201a 201b 201c 201d 201e 201f 2032 2033',
	'2036 2034 2037 2035 2038 2039 203a 203d 203e 3008 3009 a2 a3 a4 a5 20b1 300c 20a0 300d',
	'20a3 20a4 20a5 20a6 20a7 20a8 20a9 20af 20b0 20ae 20a2 20ac 20a1 20b2 20b3 20b4 20b5 20aa',
	'20ab 20b9 20ba 3003 2b 3c 3d 3e b1 ab bb d7 f7 a7 a9 ac ae b0 b5 b6 b7 2025 2026 2020 2021',
	'2022 2023 2030 2031 203b',
].join(' ');

/**
 * The combining marks U+0300 to U+036F, in the order Excel breaks ties between letters that differ
 * only by accent (acute U+0301 before grave U+0300). Others sort after, by code point.
 */
export const MARK_ORDER_HEX = [
	'30d 301 300 307 302 308 30c 306 35d 304 303 30a 328 327 30b 335 337 338 359 35a 35b 362',
	'35c 305 309 30e 30f 310 311 312 313 314 315 316 317 318 319 31a 31b 31c 31d 31e 31f 320',
	'321 322 323 324 325 326 329 32a 32b 32c 32d 32e 32f 330 331 332 333 334 339 33a 33b 33c',
	'33d 33e 33f 346 347 348 342 345 363 368 369 364 36a 365 36b 366 36c 36d 367 36e 36f',
].join(' ');
