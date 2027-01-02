# Bounded Visio EMF conversion

`parseVsdx` remains converter-free by default. Its optional `metafileConverter` callback is a trusted package injection, not a document-supplied function. Hosts must supply it only inside a disposable worker whose parent enforces a hard deadline and cancellation. A Promise timeout within the same worker cannot interrupt synchronous converter work.

The Visio editor and viewer inject the released `emf-converter` browser package on demand in
their shared worker entry. The UI sets a deadline for each job and terminates its worker on
timeout or cancellation. An edit worker keeps the pictures it converted, by the content of the
part, so an edit converts only what changed; one that uses host fonts ends after its result and
keeps nothing. The non-worker fallback never injects a converter.

## Metafiles kept as pictures

A metafile outside the vector subset below (text, bitmaps, EMF+, WMF, more records) is replayed by the same converter and
kept as an SVG picture on `image`, with `sourceMimeType: 'image/x-emf'`. On the page it is shown only as an image, where a
browser runs no script and loads nothing. An exported SVG file holds it as a `data:` picture.

A text whose letters have recorded places is asked for as one `<text>` with lists in `x` and `y` (`textPositionLists`), not as an
element for each letter: text takes most of the size of many of these files. The shared PDF writer reads the lists too
(`pdf-svg-text-places.ts`), so a metafile in a Word or PowerPoint PDF keeps its letter spacing.

Its markup is built and checked by `metafile-markup.ts`, and checked again when a scene is validated: still drawing elements,
names without a prefix except the declarations of SVG and XLink and `xml:space`, the entities `&amp;`, `&lt;`, `&gt;` and
`&quot;`, raster `data:` pictures and references inside the picture. The converter
writes a Windows metafile inside an EMF+ picture as an SVG picture of its own. That one has to pass the same check, up to three inside
each other, and its elements and pixels count with those of the picture around it.

Limits: 16 MiB and 500,000 records of input and 8 MiB of markup per metafile; 1,024 metafiles, 64 MiB of input and 32 MiB of
markup per document; 64 MiB of markup per page, each placement counted, which bounds the time a page takes to draw. These
pictures do not count as decoded pixels by their own size, which says nothing about their cost.

**Pixels.** The different raster pictures inside one metafile may have 32 million pixels together, and those of all metafiles
of a document 64 million (`metafile-pixels.ts`). They are counted from the header of each picture, when the markup is written
and again when a scene is validated.

**Time.** All pictures of a drawing share nine seconds, saved previews and bitmaps included; loading the converter does not
count (`metafile-schedule.ts`). With the first metafile, all those that shapes of the masters and of the pages being read show are drawn.
Each gets a tenth of a second first (up to 0.4 s of what quicker ones left), the smallest file first and those over
256 KiB not at all: they may hold a photo, which the converter encodes in one step, past that time and for nothing. Those that were late then get up to two seconds each, in the same order, until the time is used up. So a picture
of up to 256 KiB that takes less than a tenth of a second is drawn behind some 80 slow ones, not behind any number of them, and one that takes
longer is lost behind about four.

On a computer four times slower than the one we measure on, nine seconds draw 67 drawings and clip arts and six photos of
1,600 by 1,200 pixels in 16 colors, which take 0.27 s each where we measure. In 24-bit color they take 0.35 to
0.45 s, most of it for the converter's own PNG encoder, and one to three of the six can be missing. The time does not count towards the ten seconds a read has, and leaves six of the fifteen seconds of the
parsing worker for the rest of the drawing, as much as before. A host that allows a read less time gives pictures nine tenths
of it.

One that failed with its full two seconds is not tried again after an edit. One that had less is, with two seconds for each
edit and four in all, so that edits do not wait for the same pictures again and again. `emf-converter` looks at the clock inside its long loops as well as between records, clips every shape to the
picture before it works on it, and bounds the pixels it decodes. So there is no estimate of the work beforehand.

A metafile past any limit is left out and stays in the file. The notice says why: `emf-picture-size`, `-time`,
`-unreadable`, `-output`, `-pixels`, `-content`, `-converter` or `-budget`, or `emf-page-limit`.

An inserted EMF is placed at the size of its frame in millimetres, whatever screen it was recorded on, as Visio does.

The picture covers the frame in the EMF header, as in Visio, not the bounds of what is drawn. The same holds for the vector
path below. A WMF that carries the EMF it was made from, as Office writes them, is drawn from that EMF.

Visio ignores brightness, contrast, gamma, transparency, blur, sharpen and denoise for a metafile, and so do we; Brightness and
Contrast are disabled for one, and so is Crop, which we cannot do for a metafile yet.

## Admission and retention

This section describes the vector path, for metafiles simple enough to become shapes of the scene.

- Internal image relationships only; no network loading
- The bounded classic EMF parser checks record framing, payloads, object references, graphics state and work before conversion. This path converts only inputs the parser admits.
- The admitted vector subset includes basic shapes, validated polygons, selected mapping and clipping records, and bounded pen and brush objects. Text, bitmap drawing, EMF+, WMF, nested formats and unresolved record semantics are kept as pictures.
- At most eight unique conversion attempts and 1 MiB aggregate input per document; repeated references reuse the validated result
- At most 256 KiB, 512 records, 4096 inspected points and 2048 by 2048 pixels per converted asset; the output has to have the size of the frame
- Output sanitizer rejects unknown tags, attributes, URLs, markup, fonts, images and non-inert styles. The retained scene contains only validated numeric geometry, paint, and bounded clips
- Conversion output ceilings: 2048 nodes, 20,000 path operands, 10,000 commands and 256 KiB characters, including bounded expansion
- Retained output bounds do not constitute a peak converter heap limit. Browser workers provide termination, not a hard memory quota. Narrow input admission and the fixed converter options constrain this exposure

When the converter marks a one-unit stroke with `vector-effect="non-scaling-stroke"`, the scene stores a
hairline flag. The converter in the lockfile writes the same width for zero and one. For that version, the
bounded scan records which strokes used a zero-width pen. The adapter uses these selections only when
the number of strokes matches, the candidate paths have width one and the output has no explicit
hairlines. A fill or a null pen contributes no stroke. The screen and raster renderers apply the pixel
width at each placement, so an enlarged crop can share its scene with a smaller copy.

Failure of both paths omits the asset with a diagnostic while preserving the rest of the drawing. Successful output reports the limited primitive subset explicitly; it does not establish Microsoft Visio visual fidelity. Cached image placement, opacity, shape transforms, master inheritance and local replacement remain core-owned.

Generated tests cover admission, failure, deduplication, limits, placement and inheritance. The packed worker and browser tests render classic EMF with balanced SaveDC/RestoreDC records. In a Visio 16.0 automation probe, a bounded EMF with a custom brush and rectangle rendered after VSDX reopen. Broader record coverage and a visual comparison corpus remain open.
