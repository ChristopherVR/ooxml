# Bounded Visio EMF conversion

`parseVsdx` remains converter-free by default. Its optional `metafileConverter` callback is a trusted package injection, not a document-supplied function. Hosts must supply it only inside a disposable worker whose parent enforces a hard deadline and cancellation. A Promise timeout within the same worker cannot interrupt synchronous converter work.

The Visio editor and viewer inject the released `emf-converter` browser package on demand in
their shared worker entry. The UI sets a deadline for each job and terminates its worker on
timeout or cancellation. Edit workers that convert a metafile also terminate after returning
the result. The non-worker fallback never injects a converter.

## Admission and retention

- Internal image relationships only; no network loading
- The bounded classic EMF parser checks record framing, payloads, object references, graphics state and work before conversion. The converter receives only inputs the parser admits.
- The admitted vector subset includes basic shapes, validated polygons, selected mapping and clipping records, and bounded pen and brush objects. Text, bitmap drawing, EMF+, WMF, nested formats and unresolved record semantics remain outside conversion.
- At most eight unique conversion attempts and 1 MiB aggregate input per document; repeated references reuse the validated result
- At most 256 KiB, 512 records, 4096 inspected points and 2048 by 2048 pixels per converted asset
- Output sanitizer rejects unknown tags, attributes, URLs, markup, fonts, images and non-inert styles. The retained scene contains only validated numeric geometry, paint, and bounded clips
- Conversion output ceilings: 2048 nodes, 20,000 path operands, 10,000 commands and 256 KiB characters, including bounded expansion
- Retained output bounds do not constitute a peak converter heap limit. Browser workers provide termination, not a hard memory quota. Narrow input admission and the fixed converter options constrain this exposure

Conversion failure omits the asset with a diagnostic while preserving the rest of the drawing. Successful output reports the limited primitive subset explicitly; it does not establish Microsoft Visio visual fidelity. Cached image placement, opacity, shape transforms, master inheritance and local replacement remain core-owned.

Generated tests cover admission, failure, deduplication, limits, placement and inheritance. The packed worker and browser tests render classic EMF with balanced SaveDC/RestoreDC records and omit the whole asset when it also contains an EMF+ comment. In a Visio 16.0 automation probe, a bounded EMF with a custom brush and rectangle rendered after VSDX reopen. Broader record coverage and a visual comparison corpus remain open.
