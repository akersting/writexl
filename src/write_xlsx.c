#define R_NO_REMAP
#define STRICT_R_HEADERS
#include <string.h>
#include <Rinternals.h>
#include <R_ext/Rdynload.h>
#include <R_ext/Visibility.h>
#include <xlsxwriter.h>

typedef enum {
  COL_LOGICAL,
  COL_REAL,
  COL_INTEGER,
  COL_STRING,
  COL_DATE,
  COL_POSIXCT,
  COL_HYPERLINK,
  COL_FORMULA,
  COL_BLANK,
  COL_UNKNOWN
} R_COL_TYPE;

typedef struct comment {
  char * comment;
  lxw_comment_options options;
} Comment;

#define assert_that(a, b) bail_if(!a, b)

#define max(a,b) (a > b) ? a : b

static void bail_if(int check, const char * error){
  if(check)
    Rf_errorcall(R_NilValue, "Error in writexl: %s", error);
}

static void assert_lxw(lxw_error err){
  if(err != LXW_NO_ERROR)
    Rf_errorcall(R_NilValue, "Error in libxlsxwriter: '%s'", lxw_strerror(err));
}

static R_COL_TYPE get_type(SEXP col){
  if(Rf_inherits(col, "Date"))
    return COL_DATE;
  if(Rf_inherits(col, "POSIXct"))
    return COL_POSIXCT;
  if(Rf_inherits(col, "xl_hyperlink"))
    return COL_HYPERLINK;
  if(Rf_isString(col) && Rf_inherits(col, "xl_formula"))
    return COL_FORMULA;
  switch(TYPEOF(col)){
  case STRSXP:
    return COL_STRING;
  case INTSXP:
    return COL_INTEGER;
  case REALSXP:
    return COL_REAL;
  case LGLSXP:
    return COL_LOGICAL;
  default:
    return COL_UNKNOWN;
  };
}

//global options
static char TEMPDIR[2048] = {0};

//set to R tempdir when pkg is loaded
SEXP C_set_tempdir(SEXP dir){
  strcpy(TEMPDIR, Rf_translateChar(STRING_ELT(dir, 0)));
  return Rf_mkString(TEMPDIR);
}

SEXP C_write_data_frame_list(SEXP df_list, SEXP file, SEXP col_names, SEXP format_headers, SEXP use_zip64,
                             SEXP format_list, SEXP format_mat_list,
                             SEXP comment_headers, SEXP comment_list, SEXP comment_mat_list,
                             SEXP properties, SEXP custom_properties){
  assert_that(Rf_isVectorList(df_list), "Object is not a list");
  assert_that(Rf_isString(file) && Rf_length(file), "Invalid file path");
  assert_that(Rf_isLogical(col_names), "col_names must be logical");

  //create workbook
  lxw_workbook_options options = {
    .constant_memory = 1,
    .tmpdir = TEMPDIR,
    .use_zip64 = Rf_asLogical(use_zip64)
  };
  lxw_workbook *workbook = workbook_new_opt(Rf_translateChar(STRING_ELT(file, 0)), &options);
  assert_that(workbook, "failed to create workbook");

  //set properties
  lxw_doc_properties props = {
    .title          = TYPEOF(VECTOR_ELT(properties,  0)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  0))) : NULL,
    .subject        = TYPEOF(VECTOR_ELT(properties,  1)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  1))) : NULL,
    .author         = TYPEOF(VECTOR_ELT(properties,  2)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  2))) : NULL,
    .manager        = TYPEOF(VECTOR_ELT(properties,  3)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  3))) : NULL,
    .company        = TYPEOF(VECTOR_ELT(properties,  4)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  4))) : NULL,
    .category       = TYPEOF(VECTOR_ELT(properties,  5)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  5))) : NULL,
    .keywords       = TYPEOF(VECTOR_ELT(properties,  6)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  6))) : NULL,
    .comments       = TYPEOF(VECTOR_ELT(properties,  9)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  7))) : NULL,
    .status         = TYPEOF(VECTOR_ELT(properties,  8)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  8))) : NULL,
    .hyperlink_base = TYPEOF(VECTOR_ELT(properties,  9)) == STRSXP  ? CHAR(Rf_asChar(VECTOR_ELT(properties,  9))) : NULL,
    .created        = TYPEOF(VECTOR_ELT(properties, 10)) == REALSXP ?      Rf_asReal(VECTOR_ELT(properties, 10))  : 0
  };
  assert_lxw(workbook_set_properties(workbook, &props));

  //set custom_properties
  SEXP custom_properties_names = PROTECT(Rf_getAttrib(custom_properties, R_NamesSymbol));
  for(size_t i = 0; i < Rf_length(custom_properties); i++) {
    SEXP this_prop = VECTOR_ELT(custom_properties, i);
    char * this_name = CHAR(STRING_ELT(custom_properties_names, i));

    switch(TYPEOF(this_prop)) {
    case STRSXP:
      assert_lxw(workbook_set_custom_property_string(workbook, this_name, CHAR(Rf_asChar(this_prop))));
      break;
    case LGLSXP:
      assert_lxw(workbook_set_custom_property_boolean(workbook, this_name, Rf_asLogical(this_prop)));
      break;
    case REALSXP:
      if (Rf_length(this_prop) == 1)
        assert_lxw(workbook_set_custom_property_number(workbook, this_name, Rf_asReal(this_prop)));
      else {
        lxw_datetime dt = {
          .year  = REAL(this_prop)[0],
          .month = REAL(this_prop)[1],
          .day   = REAL(this_prop)[2],
          .hour  = REAL(this_prop)[3],
          .min   = REAL(this_prop)[4],
          .sec   = REAL(this_prop)[5]
        };
        assert_lxw(workbook_set_custom_property_datetime(workbook, this_name, &dt));
      }
      break;
    };
  }
  UNPROTECT(1);

  //how to format dates
  lxw_format * date = workbook_add_format(workbook);
  format_set_num_format(date, "yyyy-mm-dd");

  //how to format timetamps
  lxw_format * datetime = workbook_add_format(workbook);
  format_set_num_format(datetime, "yyyy-mm-dd HH:mm:ss UTC");

  //how to format hyperlinks (underline + blue)
  lxw_format * hyperlink = workbook_add_format(workbook);
  format_set_underline(hyperlink, LXW_UNDERLINE_SINGLE);
  format_set_font_color(hyperlink, LXW_COLOR_BLUE);

  //create formats
  lxw_format ** formats = (lxw_format **) R_alloc(Rf_length(format_list) + 1, sizeof(lxw_format *));
  formats[0] = NULL;
  for(size_t i = 1; i < Rf_length(format_list) + 1; i++) {
    SEXP this_format_vec = VECTOR_ELT(format_list, i - 1);
    SEXP this_names_vec = PROTECT(Rf_getAttrib(this_format_vec, R_NamesSymbol));
    formats[i] = workbook_add_format(workbook);
    assert_that(formats[i], "failed to add format");

    for(size_t j = 0; j < Rf_length(this_format_vec); j++) {
      SEXP this_format_j = VECTOR_ELT(this_format_vec, j);
      char * this_name_j = CHAR(STRING_ELT(this_names_vec, j));

      if (strcmp(this_name_j, "font_name") == 0) {
        format_set_font_name(formats[i], CHAR(Rf_asChar(this_format_j)));
      } else if (strcmp(this_name_j, "font_size") == 0) {
        format_set_font_size(formats[i], Rf_asReal(this_format_j));
      } else if (strcmp(this_name_j, "font_color") == 0) {
        format_set_font_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "bold") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_bold(formats[i]);
        }
      } else if (strcmp(this_name_j, "italic") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_italic(formats[i]);
        }
      } else if (strcmp(this_name_j, "underline") == 0) {
        format_set_underline(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "font_strikeout") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_font_strikeout(formats[i]);
        }
      } else if (strcmp(this_name_j, "font_script") == 0) {
        format_set_font_script(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "num_format") == 0) {
        format_set_num_format(formats[i], CHAR(Rf_asChar(this_format_j)));
      } else if (strcmp(this_name_j, "unlocked") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_unlocked(formats[i]);
        }
      } else if (strcmp(this_name_j, "hidden") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_hidden(formats[i]);
        }
      } else if (strcmp(this_name_j, "halign") == 0) {
        format_set_align(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "valign") == 0) {
        format_set_align(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "rotation") == 0) {
        format_set_rotation(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "text_wrap") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_text_wrap(formats[i]);
        }
      } else if (strcmp(this_name_j, "indent") == 0) {
        format_set_indent(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "shrink") == 0) {
        if (Rf_asLogical(this_format_j)) {
          format_set_shrink(formats[i]);
        }
      } else if (strcmp(this_name_j, "pattern") == 0) {
        format_set_pattern(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "bg_color") == 0) {
        format_set_bg_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "fg_color") == 0) {
        format_set_fg_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "border") == 0) {
        format_set_border(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "bottom") == 0) {
        format_set_bottom(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "top") == 0) {
        format_set_top(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "left") == 0) {
        format_set_left(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "right") == 0) {
        format_set_right(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "border_color") == 0) {
        format_set_border_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "bottom_color") == 0) {
        format_set_bottom_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "top_color") == 0) {
        format_set_top_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "left_color") == 0) {
        format_set_left_color(formats[i], Rf_asInteger(this_format_j));
      } else if (strcmp(this_name_j, "right_color") == 0) {
        format_set_right_color(formats[i], Rf_asInteger(this_format_j));
      } else {
        Rf_error("%s", this_name_j);
      }
    }
    UNPROTECT(1); //this_names_vec
  }

  //create comments
  Comment * comments = (Comment *) R_alloc(max(Rf_length(comment_list), 1), sizeof(Comment));
  memset(&comments[0], 0, sizeof(Comment));  // default of all .options is 0
  for(size_t i = 0; i < Rf_length(comment_list); i++) {
    memset(&comments[i], 0, sizeof(Comment));

    SEXP this_comment_vec = VECTOR_ELT(comment_list, i);
    SEXP this_names_vec = PROTECT(Rf_getAttrib(this_comment_vec, R_NamesSymbol));

    for(size_t j = 0; j < Rf_length(this_comment_vec); j++) {
      SEXP this_comment_j = VECTOR_ELT(this_comment_vec, j);
      char * this_name_j = CHAR(STRING_ELT(this_names_vec, j));

      if (strcmp(this_name_j, "comment") == 0) {
        comments[i].comment = Rf_translateCharUTF8(STRING_ELT(this_comment_j, 0));
      } else if (strcmp(this_name_j, "author") == 0) {
        comments[i].options.author = Rf_translateCharUTF8(STRING_ELT(this_comment_j, 0));
      } else if (strcmp(this_name_j, "visible") == 0) {
        if (Rf_asLogical(this_comment_j)) {
          comments[i].options.visible = LXW_COMMENT_DISPLAY_VISIBLE;
        } else {
          comments[i].options.visible = LXW_COMMENT_DISPLAY_HIDDEN;
        }
      } else if (strcmp(this_name_j, "width") == 0) {
        comments[i].options.width = Rf_asInteger(this_comment_j);
      } else if (strcmp(this_name_j, "height") == 0) {
        comments[i].options.height = Rf_asInteger(this_comment_j);
      } else if (strcmp(this_name_j, "x_scale") == 0) {
        comments[i].options.x_scale = Rf_asReal(this_comment_j);
      } else if (strcmp(this_name_j, "y_scale") == 0) {
        comments[i].options.y_scale = Rf_asReal(this_comment_j);
      } else if (strcmp(this_name_j, "color") == 0) {
        comments[i].options.color = Rf_asInteger(this_comment_j);
      } else if (strcmp(this_name_j, "font_name") == 0) {
        comments[i].options.font_name = CHAR(Rf_asChar(this_comment_j));
      } else if (strcmp(this_name_j, "font_size") == 0) {
        comments[i].options.font_size = Rf_asReal(this_comment_j);
      } else if (strcmp(this_name_j, "start_row") == 0) {
        comments[i].options.start_row = Rf_asInteger(this_comment_j);
      } else if (strcmp(this_name_j, "start_col") == 0) {
        comments[i].options.start_col = Rf_asInteger(this_comment_j);
      } else if (strcmp(this_name_j, "x_offset") == 0) {
        comments[i].options.x_offset = Rf_asInteger(this_comment_j);
      } else if (strcmp(this_name_j, "y_offset") == 0) {
        comments[i].options.y_offset = Rf_asInteger(this_comment_j);
      } else {
        Rf_error("%s", this_name_j);
      }
    }
    UNPROTECT(1); //this_names_vec
  }

  //iterate over sheets
  SEXP df_names = PROTECT(Rf_getAttrib(df_list, R_NamesSymbol));
  for(size_t s = 0; s < Rf_length(df_list); s++){
    int * format_mat = NULL;
    if (format_mat_list != R_NilValue) {
      format_mat = INTEGER(VECTOR_ELT(format_mat_list, s));
    }

    SEXP comment_mat = NULL;
    if (comment_mat_list != R_NilValue) {
      comment_mat = VECTOR_ELT(comment_mat_list, s);
    }

    //create sheet
    const char * sheet_name = Rf_length(df_names) > s && Rf_length(STRING_ELT(df_names, s)) ? \
      Rf_translateCharUTF8(STRING_ELT(df_names, s)) : NULL;
    lxw_worksheet *sheet = workbook_add_worksheet(workbook, sheet_name);
    assert_that(sheet, "failed to create workbook");

    //get data frame
    size_t cursor = 0;
    SEXP df = VECTOR_ELT(df_list, s);
    assert_that(Rf_inherits(df, "data.frame"), "object is not a data frame");
    SEXP names = PROTECT(Rf_getAttrib(df, R_NamesSymbol));

    //create header row
    if(Rf_asLogical(col_names)){
      int * this_format_headers = INTEGER(VECTOR_ELT(format_headers, s));
      SEXP this_comment_headers = VECTOR_ELT(comment_headers, s);
      for(size_t i = 0; i < Rf_length(names); i++) {
        assert_lxw(worksheet_write_string(sheet, cursor, i, Rf_translateCharUTF8(STRING_ELT(names, i)), formats[this_format_headers[i]]));
        if (STRING_ELT(this_comment_headers, i) != NA_STRING)
          assert_lxw(worksheet_write_comment_opt(sheet, cursor, i, Rf_translateCharUTF8(STRING_ELT(this_comment_headers, i)), &comments[0].options));
      }
      cursor++;
    }

    // number of records
    size_t cols = Rf_length(df);
    size_t rows = 0;

    // determinte how to format each column
    R_COL_TYPE coltypes[cols];
    for(size_t i = 0; i < cols; i++){
      SEXP COL = VECTOR_ELT(df, i);
      coltypes[i] = get_type(COL);
      if(!Rf_isMatrix(COL) && !Rf_inherits(COL, "data.frame"))
        rows = max(rows, Rf_length(COL));
      if(coltypes[i] == COL_DATE)
        assert_lxw(worksheet_set_column(sheet, i, i, 20, date));
      if(coltypes[i] == COL_POSIXCT)
        assert_lxw(worksheet_set_column(sheet, i, i, 20, datetime));
      if(coltypes[i] == COL_UNKNOWN)
        Rf_warning("Column '%s' has unrecognized data type.", CHAR(STRING_ELT(names, i)));
    }
    UNPROTECT(1); //names

    // Need to iterate by row first for performance
    for (size_t i = 0; i < rows; i++) {
      for(size_t j = 0; j < cols; j++){
        lxw_format * this_format = NULL;
        if (format_mat_list != R_NilValue)
          this_format = formats[format_mat[j * rows + i]];

        SEXP col = VECTOR_ELT(df, j);
        if(Rf_length(col) <= i) continue;

        if (comment_mat_list != R_NilValue && STRING_ELT(comment_mat, j * rows + i) != NA_STRING)
          assert_lxw(worksheet_write_comment_opt(sheet, cursor, j, Rf_translateCharUTF8(STRING_ELT(comment_mat, j * rows + i)), &comments[0].options));

        switch(coltypes[j]){
        case COL_DATE:{
          double val = Rf_isReal(col) ? REAL(col)[i] : INTEGER(col)[i];
          if(Rf_isReal(col) ? R_FINITE(val) : val != NA_INTEGER)
            assert_lxw(worksheet_write_number(sheet, cursor, j, 25569 + val, this_format));
          else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
        }; continue;
        case COL_POSIXCT: {
          double val = REAL(col)[i];
          if(R_FINITE(val)){
            val = 25568.0 + val / (24*60*60);
            if(val >= 60.0)
              val = val + 1.0;
            assert_lxw(worksheet_write_number(sheet, cursor, j, val , this_format));
          } else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
        }; continue;
        case COL_STRING:{
          SEXP val = STRING_ELT(col, i);
          // NB: xlsx does distinguish between empty string and NA
          if(val != NA_STRING && Rf_length(val))
            assert_lxw(worksheet_write_string(sheet, cursor, j, Rf_translateCharUTF8(val), this_format));
          else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
        }; continue;
        case COL_FORMULA:{
          SEXP val = STRING_ELT(col, i);
          if(val != NA_STRING && Rf_length(val))
            assert_lxw(worksheet_write_formula(sheet, cursor, j, Rf_translateCharUTF8(val), this_format));
          else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
        }; continue;
        case COL_HYPERLINK:{
          SEXP val = STRING_ELT(col, i);
          if(val != NA_STRING && Rf_length(val))
            assert_lxw(worksheet_write_formula(sheet, cursor, j, Rf_translateCharUTF8(val), hyperlink));
        }; continue;
        case COL_REAL:{
          double val = REAL(col)[i];
          if(val == R_PosInf)
            assert_lxw(worksheet_write_string(sheet, cursor, j, "Inf", this_format));
          else if(val == R_NegInf)
            assert_lxw(worksheet_write_string(sheet, cursor, j, "-Inf", this_format));
          else if(R_FINITE(val)) // skips NA and NAN
            assert_lxw(worksheet_write_number(sheet, cursor, j, val, this_format));
          else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
        }; continue;
        case COL_INTEGER:{
          int val = INTEGER(col)[i];
          if(val != NA_INTEGER)
            assert_lxw(worksheet_write_number(sheet, cursor, j, val, this_format));
          else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
        }; continue;
        case COL_LOGICAL:{
          int val = LOGICAL(col)[i];
          if(val != NA_LOGICAL)
            assert_lxw(worksheet_write_boolean(sheet, cursor, j, val, this_format));
          else
            assert_lxw(worksheet_write_blank(sheet, cursor, j, this_format));
          }; continue;
        default:
          continue;
        };
      }
      cursor++;
    }
  }

  //this both writes the xlsx file and frees the memory
  assert_lxw(workbook_close(workbook));
  UNPROTECT(1);
  return file;
}

SEXP C_lxw_version(void){
  return Rf_mkString(LXW_VERSION);
}

static const R_CallMethodDef CallEntries[] = {
  {"C_lxw_version",           (DL_FUNC) &C_lxw_version,            0},
  {"C_set_tempdir",           (DL_FUNC) &C_set_tempdir,            1},
  {"C_write_data_frame_list", (DL_FUNC) &C_write_data_frame_list, 12},
  {NULL, NULL, 0}
};

attribute_visible void R_init_writexl(DllInfo *dll) {
  R_registerRoutines(dll, NULL, CallEntries, NULL, NULL);
  R_useDynamicSymbols(dll, FALSE);
  R_forceSymbols(dll, TRUE);
}
