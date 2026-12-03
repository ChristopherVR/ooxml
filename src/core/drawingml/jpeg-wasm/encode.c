#include <setjmp.h>
#include <stddef.h>
#include <stdio.h>
#include <stdlib.h>
#include <jpeglib.h>

struct encode_state {
  struct jpeg_compress_struct compressor;
  struct jpeg_error_mgr errors;
  jmp_buf failure;
  unsigned char *output;
};

static void compression_failed(j_common_ptr compressor) {
  struct encode_state *state = (struct encode_state *)compressor->client_data;
  longjmp(state->failure, 1);
}

/* Standard 8-bit YCbCr JPEG, using the compression settings observed in Word PDFs. */
unsigned char *encode_jpeg(unsigned char *rgb, unsigned int width, unsigned int height,
                           unsigned long *length) {
  struct encode_state *state = calloc(1, sizeof(*state));
  *length = 0;
  if (!state) return NULL;
  struct jpeg_compress_struct *compressor = &state->compressor;
  compressor->err = jpeg_std_error(&state->errors);
  compressor->client_data = state;
  state->errors.error_exit = compression_failed;

  if (setjmp(state->failure)) {
    jpeg_destroy_compress(compressor);
    free(state->output);
    free(state);
    return NULL;
  }

  jpeg_create_compress(compressor);
  jpeg_mem_dest(compressor, &state->output, length);
  compressor->image_width = width;
  compressor->image_height = height;
  compressor->input_components = 3;
  compressor->in_color_space = JCS_RGB;
  jpeg_set_defaults(compressor);
  jpeg_set_quality(compressor, 75, TRUE);
  compressor->dct_method = JDCT_ISLOW;
  compressor->density_unit = 1;
  compressor->X_density = 220;
  compressor->Y_density = 220;
  jpeg_start_compress(compressor, TRUE);
  while (compressor->next_scanline < height) {
    JSAMPROW row = rgb + (size_t)compressor->next_scanline * width * 3;
    jpeg_write_scanlines(compressor, &row, 1);
  }
  jpeg_finish_compress(compressor);
  jpeg_destroy_compress(compressor);
  unsigned char *output = state->output;
  free(state);
  return output;
}
