#define FFI_SCOPE "libxls"
#define FFI_LIB "libxls.so"

typedef uint8_t BYTE;
typedef uint16_t WORD;
typedef uint32_t DWORD;

typedef enum {
    LIBXLS_OK,
    LIBXLS_ERROR_OPEN,
    LIBXLS_ERROR_SEEK,
    LIBXLS_ERROR_READ,
    LIBXLS_ERROR_PARSE,
    LIBXLS_ERROR_MALLOC,
    LIBXLS_ERROR_UNSUPPORTED_ENCRYPTION,
    LIBXLS_ERROR_NULL_ARGUMENT
} xls_error_t;

typedef struct st_olefiles_data {
    char *name;
    DWORD start;
    DWORD size;
} st_olefiles_data;

typedef struct st_olefiles {
    long count;
    struct st_olefiles_data *file;
} st_olefiles;

typedef struct OLE2 {
    void *file;
    const void *buffer;
    size_t buffer_len;
    size_t buffer_pos;

    WORD lsector;
    WORD lssector;
    DWORD cfat;
    DWORD dirstart;

    DWORD sectorcutoff;
    DWORD sfatstart;
    DWORD csfat;
    DWORD difstart;
    DWORD cdif;

    DWORD *SecID;
    DWORD SecIDCount;

    DWORD *SSecID;
    DWORD SSecIDCount;

    BYTE *SSAT;
    DWORD SSATCount;

    st_olefiles files;
} OLE2;

typedef struct OLE2Stream {
    OLE2 *ole;
    DWORD start;
    size_t pos;
    size_t cfat;
    size_t size;
    size_t fatpos;
    BYTE *buf;
    DWORD bufsize;
    BYTE eof;
    BYTE sfat;
} OLE2Stream;

typedef struct st_sheet_data {
    DWORD filepos;
    BYTE visibility;
    BYTE type;
    char *name;
} st_sheet_data;

typedef struct st_sheet {
    DWORD count;
    struct st_sheet_data *sheet;
} st_sheet;

typedef struct st_font_data {
    WORD height;
    WORD flag;
    WORD color;
    WORD bold;
    WORD escapement;
    BYTE underline;
    BYTE family;
    BYTE charset;
    char *name;
} st_font_data;

typedef struct st_font {
    DWORD count;
    struct st_font_data *font;
} st_font;

typedef struct st_format_data {
    WORD index;
    char *value;
} st_format_data;

typedef struct st_format {
    DWORD count;
    struct st_format_data *format;
} st_format;

typedef struct st_xf_data {
    WORD font;
    WORD format;
    WORD type;
    BYTE align;
    BYTE rotation;
    BYTE ident;
    BYTE usedattr;
    DWORD linestyle;
    DWORD linecolor;
    WORD groundcolor;
} st_xf_data;

typedef struct st_xf {
    DWORD count;
    struct st_xf_data *xf;
} st_xf;

typedef struct str_sst_string {
    char *str;
} str_sst_string;

typedef struct st_sst {
    DWORD count;
    DWORD lastid;
    DWORD continued;
    DWORD lastln;
    DWORD lastrt;
    DWORD lastsz;
    struct str_sst_string *string;
} st_sst;

typedef struct st_cell_data {
    WORD id;
    WORD row;
    WORD col;
    WORD xf;
    char *str;
    double d;
    int32_t l;
    WORD width;
    WORD colspan;
    WORD rowspan;
    BYTE isHidden;
} st_cell_data;

typedef struct st_cell {
    DWORD count;
    struct st_cell_data *cell;
} st_cell;

typedef struct st_row_data {
    WORD index;
    WORD fcell;
    WORD lcell;
    WORD height;
    WORD flags;
    WORD xf;
    BYTE xfflags;
    st_cell cells;
} st_row_data;

typedef struct st_row {
    WORD lastcol;
    WORD lastrow;
    struct st_row_data *row;
} st_row;

typedef struct st_colinfo_data {
    WORD first;
    WORD last;
    WORD width;
    WORD xf;
    WORD flags;
} st_colinfo_data;

typedef struct st_colinfo {
    DWORD count;
    struct st_colinfo_data *col;
} st_colinfo;

typedef struct xlsWorkBook {
    OLE2Stream *olestr;
    int32_t filepos;

    BYTE is5ver;
    BYTE is1904;
    WORD type;
    WORD activeSheetIdx;

    WORD codepage;
    char *charset;
    st_sheet sheets;
    st_sst sst;
    st_xf xfs;
    st_font fonts;
    st_format formats;

    char *summary;
    char *docSummary;

    void *converter;
    void *utf16_converter;
    void *utf8_locale;

    size_t summary_len;
    size_t docSummary_len;
} xlsWorkBook;

typedef struct xlsWorkSheet {
    DWORD filepos;
    WORD defcolwidth;
    st_row rows;
    xlsWorkBook *workbook;
    st_colinfo colinfo;
} xlsWorkSheet;

typedef struct st_cell_data xlsCell;
typedef struct st_row_data xlsRow;

const char *xls_getVersion(void);
const char *xls_getError(xls_error_t code);

xlsWorkBook *xls_open_file(const char *file, const char *charset, xls_error_t *outError);
void xls_close_WB(xlsWorkBook *pWB);

xlsWorkSheet *xls_getWorkSheet(xlsWorkBook *pWB, int num);
xls_error_t xls_parseWorkSheet(xlsWorkSheet *pWS);
void xls_close_WS(xlsWorkSheet *pWS);

xlsRow *xls_row(xlsWorkSheet *pWS, WORD cellRow);
