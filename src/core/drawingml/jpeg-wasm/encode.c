#include <setjmp.h>
#include <stddef.h>
#include <stdio.h>
#include <stdlib.h>
#include <jpeglib.h>

struct jpeg_state {
  struct jpeg_compress_struct compressor;
  struct jpeg_decompress_struct decoder;
  struct jpeg_error_mgr encode_errors;
  struct jpeg_error_mgr decode_errors;
  jmp_buf failure;
  unsigned char *output;
};

static void jpeg_failed(j_common_ptr codec) {
  struct jpeg_state *state = (struct jpeg_state *)codec->client_data;
  longjmp(state->failure, 1);
}

static void decode_message(j_common_ptr codec, int level) {
  if (level < 0) jpeg_failed(codec);
}

static void free_state(struct jpeg_state *state) {
  jpeg_destroy_compress(&state->compressor);
  jpeg_destroy_decompress(&state->decoder);
  free(state->output);
  free(state);
}

/* Standard 8-bit JPEG, using the compression settings observed in Word PDFs. */
static void configure_compressor(struct jpeg_state *state, unsigned int width, unsigned int height,
                                 J_COLOR_SPACE color, unsigned long *length) {
  struct jpeg_compress_struct *compressor = &state->compressor;
  compressor->err = jpeg_std_error(&state->encode_errors);
  compressor->client_data = state;
  state->encode_errors.error_exit = jpeg_failed;
  jpeg_create_compress(compressor);
  jpeg_mem_dest(compressor, &state->output, length);
  compressor->image_width = width;
  compressor->image_height = height;
  compressor->input_components = color == JCS_GRAYSCALE ? 1 : 3;
  compressor->in_color_space = color;
  jpeg_set_defaults(compressor);
  jpeg_set_quality(compressor, 75, TRUE);
  compressor->dct_method = JDCT_ISLOW;
  compressor->density_unit = 1;
  compressor->X_density = 220;
  compressor->Y_density = 220;
}

static unsigned char *finish_jpeg(struct jpeg_state *state) {
  jpeg_finish_compress(&state->compressor);
  unsigned char *output = state->output;
  state->output = NULL;
  free_state(state);
  return output;
}

unsigned char *encode_jpeg(unsigned char *rgb, unsigned int width, unsigned int height,
                           unsigned long *length) {
  struct jpeg_state *state = calloc(1, sizeof(*state));
  *length = 0;
  if (!state) return NULL;
  if (setjmp(state->failure)) {
    free_state(state);
    return NULL;
  }
  configure_compressor(state, width, height, JCS_RGB, length);
  struct jpeg_compress_struct *compressor = &state->compressor;
  jpeg_start_compress(compressor, TRUE);
  while (compressor->next_scanline < height) {
    JSAMPROW row = rgb + (size_t)compressor->next_scanline * width * 3;
    jpeg_write_scanlines(compressor, &row, 1);
  }
  return finish_jpeg(state);
}

/* Re-encode an inspected JPEG one scanline at a time, retaining its grayscale or RGB model. */
unsigned char *recompress_jpeg(const unsigned char *bytes, unsigned long size,
                               unsigned int width, unsigned int height, unsigned long *length) {
  struct jpeg_state *state = calloc(1, sizeof(*state));
  *length = 0;
  if (!state) return NULL;
  if (setjmp(state->failure)) {
    free_state(state);
    return NULL;
  }
  struct jpeg_decompress_struct *decoder = &state->decoder;
  decoder->err = jpeg_std_error(&state->decode_errors);
  decoder->client_data = state;
  state->decode_errors.error_exit = jpeg_failed;
  state->decode_errors.emit_message = decode_message;
  jpeg_create_decompress(decoder);
  jpeg_mem_src(decoder, bytes, size);
  if (jpeg_read_header(decoder, TRUE) != JPEG_HEADER_OK ||
      decoder->image_width != width || decoder->image_height != height ||
      (decoder->num_components != 1 && decoder->num_components != 3)) {
    free_state(state);
    return NULL;
  }
  J_COLOR_SPACE color = decoder->num_components == 1 ? JCS_GRAYSCALE : JCS_RGB;
  decoder->out_color_space = color;
  decoder->dct_method = JDCT_ISLOW;
  jpeg_start_decompress(decoder);
  configure_compressor(state, width, height, color, length);
  struct jpeg_compress_struct *compressor = &state->compressor;
  if (decoder->saw_JFIF_marker) {
    compressor->density_unit = decoder->density_unit;
    compressor->X_density = decoder->X_density;
    compressor->Y_density = decoder->Y_density;
  }
  jpeg_start_compress(compressor, TRUE);
  JSAMPARRAY row = (*decoder->mem->alloc_sarray)((j_common_ptr)decoder, JPOOL_IMAGE,
                                                width * decoder->output_components, 1);
  while (decoder->output_scanline < height) {
    jpeg_read_scanlines(decoder, row, 1);
    jpeg_write_scanlines(compressor, row, 1);
  }
  jpeg_finish_decompress(decoder);
  return finish_jpeg(state);
}
