#ifndef __LXW_FAST_STREAM_H__
#define __LXW_FAST_STREAM_H__

#include <stdio.h>
#include <stdint.h>
#include <stddef.h>
#include <pthread.h>
#include <zlib.h>

#ifdef __cplusplus
extern "C" {
#endif

#define LXW_FS_XML_BUF_SIZE (256 * 1024)
#define LXW_FS_Z_OUT_SIZE   (256 * 1024)

/* Cell type codes for worksheet_write_row_fast() / worksheet_write_scaled_decimal_row() */
#define LXW_FAST_CELL_EMPTY  0
#define LXW_FAST_CELL_NUMBER 1
#define LXW_FAST_CELL_STRING 2
#define LXW_FAST_CELL_BLANK  3
#define LXW_FAST_CELL_URL    4

typedef struct lxw_fast_stream {
    FILE *tmpfile;
    char *xml_bufs[2];
    char *xml_buf;
    int   cur_buf;
    size_t xml_pos;
    unsigned char *z_out;
    z_stream zs;
    int z_active;
    int compression_level;
    int64_t last_row;
    int64_t owner_pid;
    uint64_t uncompressed_len;
    uint64_t tmpfile_bytes;
    uLong crc;
    int io_error;
    int finished;

    /* Lazily spawned 2-buffer background deflate worker */
    int async_attempted;
    int async_active;
    pthread_t worker;
    pthread_mutex_t mu;
    pthread_cond_t cv_work;
    pthread_cond_t cv_done;
    int pending_buf;
    size_t pending_len;
    int shutdown;

    /* Single-row staging buffer to preserve same-row mutation semantics */
    int has_pending_row;
    uint32_t pending_row_num;
    uint32_t pending_count;
    uint32_t pending_cap;
    uint32_t pending_url_count;
    uint8_t *p_types;
    double *p_nums;
    size_t *p_str_offs;
    uint32_t *p_str_lens;
    void **p_fmts;
    char *p_str_buf;
    size_t p_str_cap;
    size_t p_str_used;
} lxw_fast_stream;

lxw_fast_stream *lxw_fast_stream_new(FILE *tmpfile, int compression_level);
void lxw_fast_stream_free(lxw_fast_stream *fs);
int lxw_fast_stream_has_io_error(lxw_fast_stream *fs);
int lxw_fast_stream_is_inherited(const lxw_fast_stream *fs);
void lxw_fast_stream_discard_inherited_file(FILE *fp);
void lxw_fast_stream_set_io_error(lxw_fast_stream *fs);
int lxw_fast_stream_stage_row(lxw_fast_stream *fs, uint32_t row_num,
                              uint32_t count, const uint8_t *types,
                              const double *nums, const char *const *strs,
                              const uint32_t *str_lens, void *const *formats,
                              uint32_t url_count);
int lxw_fast_stream_write(lxw_fast_stream *fs, const char *data, size_t len);
int lxw_fast_stream_finish_body(lxw_fast_stream *fs);

int lxw_fast_u32_to_str(char *buf, uint32_t v);
int lxw_fast_fmt_g16(char *buf, double v);
double lxw_fast_exact_dec128_mul(int sign, uint64_t m_sig, int m_exp,
                                 uint64_t p_sig, int p_exp);

void lxw_fast_stream_row_open(lxw_fast_stream *fs, const char *row_str, int row_len);
void lxw_fast_stream_row_close(lxw_fast_stream *fs);
void lxw_fast_stream_num_cell(lxw_fast_stream *fs, uint16_t col,
                              const char *row_str, int row_len,
                              int32_t style_index, double val);
void lxw_fast_stream_str_cell(lxw_fast_stream *fs, uint16_t col,
                              const char *row_str, int row_len,
                              int32_t style_index, const char *str,
                              size_t str_len, int already_ctrl_escaped);
void lxw_fast_stream_blank_cell(lxw_fast_stream *fs, uint16_t col,
                                const char *row_str, int row_len,
                                int32_t style_index);
void lxw_fast_stream_bool_cell(lxw_fast_stream *fs, uint16_t col,
                               const char *row_str, int row_len,
                               int32_t style_index, int truthy);

uint64_t lxw_fast_stream_last_closed_tmpfile_bytes(void);
void lxw_fast_stream_reset_tmpfile_bytes(void);
void lxw_fast_stream_record_tmpfile_bytes(uint64_t bytes);

#ifdef __cplusplus
}
#endif

#endif /* __LXW_FAST_STREAM_H__ */
