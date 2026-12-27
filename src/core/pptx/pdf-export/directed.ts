// What right-to-left text in a presentation PDF needs, loaded with the first of it (`directions.ts`).
export { bidiPdfLines, pdfLineWidth, pdfTextPiece, visualPdfText } from '../../pdf/bidi-text';
export { firstStrongDirection } from '../../text/bidi-levels';
export { displayOrder, markLineDirections } from '../converter/svg-line-direction';
