#ifndef FERRUM_EXCEL_H
#define FERRUM_EXCEL_H

#include <stddef.h>
#include <stdint.h>

/* Version 1 ABI. 64-bit only. Every struct is explicit and naturally aligned.
   Rust owns batch buffers for the duration of the callback only. The callback
   must not retain pointers and must not be invoked after ferrum_excel_scan
   returns. Strings, vectors, and Rust enums are not exposed. */

#define FERRUM_EXCEL_ABI_VERSION 1u

#define FERRUM_CELL_NULL 0u
#define FERRUM_CELL_BOOL 1u
#define FERRUM_CELL_INT64 2u
#define FERRUM_CELL_FLOAT64 3u
#define FERRUM_CELL_STRING 4u

#define FERRUM_STATUS_OK 0
#define FERRUM_STATUS_EARLY_EXIT 1
#define FERRUM_STATUS_CANCELLED 2
#define FERRUM_STATUS_CALLBACK_EXCEPTION 3
#define FERRUM_STATUS_ERROR 4
#define FERRUM_STATUS_PANIC 5
#define FERRUM_STATUS_ABI_MISMATCH 6

#define FERRUM_ERR_EMPTY_NAME 1
#define FERRUM_ERR_DUPLICATE_NAME 2
#define FERRUM_ERR_SHEET_NOT_FOUND 3
#define FERRUM_ERR_HEADER_NOT_FOUND 4
#define FERRUM_ERR_AMBIGUOUS_HEADER 5
#define FERRUM_ERR_NON_NUMERIC_FILTER 6
#define FERRUM_ERR_UNSUPPORTED 7
#define FERRUM_ERR_OVERSIZED_ROW 8
#define FERRUM_ERR_INVALID_SETTINGS 9
#define FERRUM_ERR_MALFORMED 10
#define FERRUM_ERR_IO 11
#define FERRUM_ERR_CALLBACK 12

#define FERRUM_CB_CONTINUE 0
#define FERRUM_CB_STOP 1
#define FERRUM_CB_EXCEPTION 2

typedef struct FerrumCell {
    int64_t int_value;     /* 0 */
    double float_value;    /* 8 */
    uint32_t str_offset;   /* 16, into batch utf8 */
    uint32_t str_len;      /* 20 */
    uint8_t ty;            /* 24 */
    uint8_t bool_value;    /* 25 */
    uint16_t reserved0;    /* 26 */
    uint32_t reserved1;    /* 28, size 32 */
} FerrumCell;

typedef struct FerrumBatchView {
    uint32_t row_count;            /* 0 */
    uint32_t column_count;         /* 4 */
    const uint32_t *source_rows;   /* 8, one-based, row_count entries */
    const FerrumCell *cells;       /* 16, row-major */
    const uint8_t *utf8;           /* 24 */
    uint32_t utf8_len;             /* 32 */
    uint32_t reserved;             /* 36, size 40 */
} FerrumBatchView;

typedef struct FerrumByteSpan {
    const uint8_t *ptr; /* 0 */
    uint64_t len;       /* 8, size 16 */
} FerrumByteSpan;

typedef struct FerrumErrorInfo {
    int32_t code;          /* 0 */
    uint32_t row;          /* 4, one-based, 0 if not a cell */
    uint32_t column;       /* 8, one-based, 0 if not a cell */
    uint32_t message_len;  /* 12, bytes written to the caller buffer, size 16 */
} FerrumErrorInfo;

typedef int32_t (*FerrumBatchCallback)(const FerrumBatchView *batch, void *user);

typedef struct FerrumCancel FerrumCancel;

typedef struct FerrumScanRequest {
    uint32_t abi_version;              /* 0 */
    uint32_t struct_size;              /* 4 */
    uint32_t max_rows;                 /* 8 */
    uint32_t max_bytes;                /* 12 */
    uint32_t has_filter;               /* 16, 0 or 1 */
    uint32_t reserved0;                /* 20 */
    const uint8_t *path_ptr;           /* 24 */
    uint64_t path_len;                 /* 32 */
    const uint8_t *sheet_ptr;          /* 40 */
    uint64_t sheet_len;                /* 48 */
    const FerrumByteSpan *columns_ptr; /* 56 */
    uint64_t column_count;             /* 64 */
    const uint8_t *filter_ptr;         /* 72, ignored unless has_filter */
    uint64_t filter_len;               /* 80 */
    int64_t filter_min;                /* 88 */
    FerrumBatchCallback callback;      /* 96 */
    void *user_data;                   /* 104 */
    FerrumCancel *cancel;              /* 112, nullable, size 120 */
} FerrumScanRequest;

typedef struct FerrumAbiLayout {
    uint32_t abi_version;
    uint32_t cell_size;
    uint32_t cell_align;
    uint32_t cell_off_int;
    uint32_t cell_off_float;
    uint32_t cell_off_str_off;
    uint32_t cell_off_str_len;
    uint32_t cell_off_ty;
    uint32_t cell_off_bool;
    uint32_t batch_size;
    uint32_t batch_off_source_rows;
    uint32_t batch_off_cells;
    uint32_t batch_off_utf8;
    uint32_t batch_off_utf8_len;
    uint32_t request_size;
    uint32_t error_size;
    uint32_t span_size;
    uint32_t pointer_size;
} FerrumAbiLayout;

uint32_t ferrum_excel_abi_version(void);
void ferrum_excel_abi_layout(FerrumAbiLayout *out);
FerrumCancel *ferrum_excel_cancel_create(void);
void ferrum_excel_cancel_signal(FerrumCancel *cancel);
void ferrum_excel_cancel_destroy(FerrumCancel *cancel);

/* Synchronous. Writes a UTF-8 message into err_buf when status is ERROR.
   err_info may be null. The callback runs on the calling thread. */
int32_t ferrum_excel_scan(
    const FerrumScanRequest *request,
    uint8_t *err_buf,
    size_t err_buf_len,
    FerrumErrorInfo *err_info);

#endif
