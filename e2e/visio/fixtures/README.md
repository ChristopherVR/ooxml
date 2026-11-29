# Owned binary Visio fixture

`owned-v11.vsd` is the original Apache-2.0 synthetic fixture from
ChristopherVR/ole2, commit `10668a2ba9bdc076b575290c9a84a40db305b718`.
Generator: `test/fixtures/vsd/generated.ts`; provenance:
`test/fixtures/provenance.json`. SHA-256:
`a3781bcdaadfb48f3e9669808930013197b541af164dd9e44932da6d744ef36e`.

It exercises compressed pointers, a finite page, one literal transform,
UTF-16 text, move/line geometry and opaque preserved content. Independent
libvisio callback and Windows IStorage checks establish only those scoped
assertions. It was not produced by native Visio. Microsoft Visio 16 rejects
this synthetic file as a newer or unrecognized version (HRESULT -2032466854).
It establishes parser mechanics and independent libvisio callbacks, not a
native-valid VSD file or native writer acceptance. The fixture is test-only
and is excluded from published viewer packages.

# Font subset

`fonts/NotoSerif-GreekCyrillic.subset.ttf` is a subset of Noto Serif Regular 2.015 (SIL Open
Font License 1.1, `fonts/OFL.txt`), made with fontTools `pyftsubset` from the installed file:
U+0020 to U+007E, U+00A0, U+0301, Greek U+0391 to U+03A9 and U+03B1 to U+03C9, and Cyrillic
U+0410 to U+044F, with `--no-hinting` and the `kern`, `liga`, `ccmp`, `mark` and `mkmk`
features. `host-fonts-textwidth.spec.ts` supplies it as a host font to measure text outside
Latin.

`fonts/NotoNaskhArabic-Arabic.subset.ttf` is a subset of Noto Naskh Arabic Regular 2.019 (SIL Open
Font License 1.1; the Noto Project Authors' copyright is in the file's name table), made with
fontTools `pyftsubset` from the installed file: U+0020 to U+007E, U+00A0, the Arabic letters U+0621
to U+064A and the joiners U+200C and U+200D, with `--no-hinting` and every layout feature kept, so
it joins as the full face does. `host-fonts-textwidth.spec.ts` supplies it as a host font to check
that Arabic is measured shaped, as Visio 16 does.
