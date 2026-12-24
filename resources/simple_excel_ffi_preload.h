#define FFI_SCOPE "simple_excel"
#define FFI_LIB "libsimple_excel.so"

typedef struct SeReader SeReader;
typedef struct SeWriter SeWriter;

const char* se_version(void);
void se_string_free(void* ptr);

uint8_t* se_get_sheet_names(
    const char* path,
    const char* type_hint,
    uint8_t** out_error
);

uint8_t* se_get_first_row(
    const char* path,
    const char* type_hint,
    const char* sheet_name,
    int32_t sheet_index,
    uint8_t delimiter,
    int32_t preserve_dates,
    uint8_t** out_error
);

SeReader* se_reader_open(
    const char* path,
    const char* type_hint,
    const char* sheet_name,
    int32_t sheet_index,
    size_t batch_size,
    uint8_t delimiter,
    int32_t has_header_row,
    const char* headers_json,
    const char* select_columns_json,
    int32_t preserve_dates
);

int32_t se_reader_next_batch(
    SeReader* reader,
    const char** out_ptr,
    size_t* out_len
);

const char* se_reader_last_error(const SeReader* reader);
void se_reader_close(SeReader* reader);

SeWriter* se_writer_open(
    const char* path,
    const char* type_hint,
    uint8_t delimiter,
    int32_t add_bom,
    uint8_t** out_error
);

int32_t se_writer_add_sheet(SeWriter* writer, const char* name);
int32_t se_writer_name_current_sheet(SeWriter* writer, const char* name);
int32_t se_writer_add_rows(SeWriter* writer, const uint8_t* rows_json, size_t rows_json_len);
const char* se_writer_last_error(const SeWriter* writer);
int32_t se_writer_close(SeWriter* writer);
void se_writer_free(SeWriter* writer);
