#' Export to xlsx
#'
#' Writes a data frame to an xlsx file. To create an xlsx with (multiple) named
#' sheets, simply set \code{x} to a named list of data frames.
#'
#' Currently supports strings, numbers, booleans and dates. Formatting options
#' may be added in future versions.
#'
#' \if{html}{
#' \out{
#' <link rel="stylesheet" type="text/css" href="https://jeroen.github.io/clippy/clippy.min.css" media="all">
#' <script src="https://jeroen.github.io/clippy/bundle.js"></script>
#' }}
#'
#' @export
#' @aliases writexl
#' @useDynLib writexl C_write_data_frame_list
#' @param x data frame or named list of data frames that will be sheets in the xlsx
#' @param path a file name to write to
#' @param col_names write column names at the top of the file?
#' @param format_headers make the \code{col_names} in the xlsx centered and bold?
#' Can also be a single int or string referencing an element of \code{formats} or
#' (a list of) such integer/character vectors with one element per col for each
#' data frame in \code{x}.
#' @param use_zip64 use \href{https://en.wikipedia.org/wiki/Zip_(file_format)#ZIP64}{zip64}
#' to enable support for 4GB+ xlsx files. Not all platforms can read this.
#' @param formats a list of formats, each created by a call to \code{\link{new_format}}
#' @param format_mat matrix or list of matrices, one for each data frame in \code{x} and
#' with matching dimensions, indicating which of the \code{formats} to apply to a cell.
#' An \code{NA} (or \code{0}) value means no formatting for the respective cell. The matrices
#' can refer to the \code{formats} by (integer) ids or by name. The latter requires \code{formats}
#' to be a named list. For efficiency reasons, it is recommended to use integer matrices
#' without \code{NA}s, i.e. use \code{0L} to indicate "no formatting".
#' @param comment_headers a character vector of comments to add to the header row wrapped
#' in \code{I()}. \code{NA} implies no comment for the respective cell.
#' @param comments a list of comments, each created by a call to \code{\link{new_comment}}.
#' These comments can be referenced (by index and name) by \code{comment_mat}
#' (note: this is not implemented yet). Additionally, the very first object of this list
#' is used to set the options for comments created by a \code{comment_mat} wrapped in
#' \code{I()}. In this case the \code{comment} element is ignored and should be set
#' to \code{NULL} explicitly in the call to \code{\link{new_comment}} for clarity.
#' @param comment_mat character matrix of comments wrapped in \code{I()} or list of
#' such matrices, one for each data frame in \code{x} and with matching dimensions.
#' \code{NA} implies no comment for the respective cell.
#' @param properties a named list with scalar values for some or all of the following
#' properties: "title", "subject", "author", "manager", "company", "category",
#' "keywords", "comment", "status", "hyperlink_base" and "created". All of the values
#' must be strings, except for "created", which must be of type "POSIXct".
#' \code{properties()} is a convenience function to create a list with the correct names.
#' @param custom_properties a named list of scalar values of types "character",
#' "logical", "numeric", "Date" or "POSIXct" to set as custom properties for the
#' workbook. Excel limits both names and (string) values to 255 characters.
#' @examples # Roundtrip example with single excel sheet named 'mysheet'
#' tmp <- write_xlsx(list(mysheet = iris))
#' readxl::read_xlsx(tmp)
write_xlsx <- function(x, path = tempfile(fileext = ".xlsx"), col_names = TRUE,
                       format_headers = TRUE, use_zip64 = FALSE, formats = list(),
                       format_mat = NULL, comment_headers = NULL,
                       comments = list(), comment_mat = NULL,
                       properties = list(), custom_properties = list()){
  if(is.data.frame(x))
    x <- list(x)
  if(!is.list(x) || !all(vapply(x, is.data.frame, logical(1))))
    stop("Argument x must be a data frame or list of data frames")
  x <- lapply(x, normalize_df)

  checkmate::assert_list(formats, types = "lxw_format")
  checkmate::assert_list(comments, types = "lxw_comment")

  # process format_headers ----
  checkmate::assert(
    checkmate::check_flag(format_headers),
    checkmate::check_integerish(format_headers),
    checkmate::check_character(format_headers),
    checkmate::check_list(format_headers, types = c("integerish", "character"))
  )

  if (isTRUE(format_headers)) {
    formats <- c(formats,
                 list(new_format(bold = TRUE, halign = lxw_format_halignments[["LXW_ALIGN_CENTER"]])))
    format_headers <- length(formats)
  } else if (isFALSE(format_headers)) {
    format_headers <- NA_integer_
  }

  if (is.atomic(format_headers) && length(format_headers) == 1L) {
    format_headers <- lapply(x, function(df) rep(format_headers, ncol(df)))
  } else if (is.atomic(format_headers)) {
    format_headers <- list(format_headers)
  }

  # ensure lengths of vecs in format_headers match the ncols of dfs in x
  stopifnot(length(x) == length(format_headers))
  stopifnot(all(vapply(seq_along(x), function(i) length(format_headers[[i]]) == ncol(x[[i]]), NA)))

  # convert format_headers into a list of integer vectors and replace NA (indicating no format) with 0L
  format_headers <- normalize_format_spec(format_headers, formats)

  # process format_mat ----
  checkmate::assert(
    checkmate::check_matrix(format_mat, null.ok = TRUE),
    checkmate::check_list(format_mat, types = "matrix", null.ok = TRUE)
  )

  if (!is.null(format_mat)) {
    if (is.matrix(format_mat))
      format_mat <- list(format_mat)

    # ensure dims of mats in format_mat match those of dfs in x
    stopifnot(length(x) == length(format_mat))
    stopifnot(all(vapply(seq_along(x), function(i) identical(dim(x[[i]]), dim(format_mat[[i]])), NA)))

    # convert format_mat into a list of integer matrices and replace NA (indicating no format) with 0L
    format_mat <- normalize_format_spec(format_mat, formats)

    # ensure dates and date-times are correctly formatted, except if explicitly requested otherwise
    ret <- fix_formats(x = x, formats = formats, format_mat = format_mat, what = "Date", num_format = "yyyy-mm-dd")
    formats <- ret[["formats"]]
    format_mat <- ret[["format_mat"]]

    ret <- fix_formats(x = x, formats = formats, format_mat = format_mat, what = "POSIXct", num_format = "yyyy-mm-dd HH:mm:ss UTC")
    formats <- ret[["formats"]]
    format_mat <- ret[["format_mat"]]
  }

  # process comment_headers ----
  checkmate::assert(
    checkmate::check_character(comment_headers, null.ok = TRUE),
    checkmate::check_list(comment_headers, types = "character", null.ok = TRUE)
  )

  if (is.character(comment_headers))
    comment_headers <- list(comment_headers)
  else if (is.null(comment_headers))
    comment_headers <- lapply(x, function(df) I(rep(NA_character_, ncol(df))))

  # ensure lengths of vecs in comment_headers match the ncols of dfs in x
  stopifnot(length(x) == length(comment_headers))
  stopifnot(all(vapply(seq_along(x), function(i) length(comment_headers[[i]]) == ncol(x[[i]]), NA)))

  # until we implement the rest ...
  stopifnot(all(vapply(comment_headers, function(vec) is.character(vec) && inherits(vec, "AsIs"), NA)))

  # process comment_mat ----
  checkmate::assert(
    checkmate::check_matrix(comment_mat, null.ok = TRUE),
    checkmate::check_list(comment_mat, types = "matrix", null.ok = TRUE)
  )

  if (!is.null(comment_mat)) {
    if (is.matrix(comment_mat))
      comment_mat <- list(comment_mat)

    # ensure dims of mats in comment_mat match those of dfs in x
    stopifnot(length(x) == length(comment_mat))
    stopifnot(all(vapply(seq_along(x), function(i) identical(dim(x[[i]]), dim(comment_mat[[i]])), NA)))

    # until we implement the rest ...
    stopifnot(all(vapply(comment_mat, function(mat) is.character(mat) && inherits(mat, "AsIs"), NA)))
  }

  # process properties ----
  all_char_properties <- c("title", "subject", "author", "manager", "company", "category",
                           "keywords", "comment", "status", "hyperlink_base")
  checkmate::assert_list(properties, names = "unique")
  checkmate::assert_subset(names(properties), c(all_char_properties, "created"))
  lapply(properties[all_char_properties], checkmate::assert_string, null.ok = TRUE, .var.name = "propterties[[i]]")
  checkmate::assert_posixct(properties[["created"]], len = 1, null.ok = TRUE)
  properties <- properties[c(all_char_properties, "created")]
  if (!is.null(properties[["created"]]))
    properties[["created"]] <- as.double(properties[["created"]])

  # process custom_properties ----
  checkmate::assert_list(custom_properties,
                         c("character", "logical", "numeric", "Date", "POSIXct"),
                         names = "unique")
  checkmate::assert_character(names(custom_properties), max.chars = 255, null.ok = TRUE)
  custom_properties <- lapply(custom_properties, function(prop) {
    checkmate::assert_scalar(prop, .var.name = "custom_propterties[[i]]")
    if (is.character(prop)) {
      checkmate::assert_string(prop, max.chars = 255, .var.name = "custom_propterties[[i]]")
    } else if (is.numeric(prop)) {
      as.double(prop)
    } else if (inherits(prop, "Date") || inherits(prop, "POSIXct")) {
      c(  # use double vec, not list -> easier in C code
        year  = as.integer(lubridate::year(prop)),
        month = as.integer(lubridate::month(prop)),
        day   = as.integer(lubridate::day(prop)),
        hour  = as.integer(lubridate::hour(prop)), # hour, min & sec seem to be ignored by Excel
        min   = as.integer(lubridate::minute(prop)),
        sec   = as.double(lubridate::second(prop))
      )
    } else {
      prop
    }
  })

  if(any(nchar(names(x)) > 31)){
    warning("Truncating sheet name(s) to 31 characters")
    names(x) <- substring(names(x), 1, 29)
  }
  nm <- names(x)
  if(length(unique(nm)) <  length(nm)){
    warning("Deduplicating sheet names")
    names(x) <- make.unique(substring(names(x), 1, 28), sep = "_")
  }
  stopifnot(is.character(path) && length(path))
  path <- normalizePath(path, mustWork = FALSE)
  ret <- .Call(C_write_data_frame_list, x, path, col_names, format_headers, use_zip64,
               formats, format_mat, comment_headers, comments, comment_mat,
               properties, custom_properties)
  invisible(ret)
}

normalize_df <- function(df){
  if(nrow(df) > 1024^2){
    stop("the xlsx format does not support tables with 1M+ rows")
  }
  # Types to coerce to strings
  for(i in which(vapply(df, inherits, logical(1), c("factor", "hms")))){
    df[[i]] <- as.character(df[[i]])
  }
  for(i in which(vapply(df, function(x){is.integer(x) && inherits(x, "POSIXct")}, logical(1)))){
    df[[i]] <- as.POSIXct(as.double(df[[i]]))
  }
  for(i in which(vapply(df, inherits, logical(1), "POSIXlt"))){
    df[[i]] <- as.POSIXct(df[[i]])
  }
  for(i in which(vapply(df, inherits, logical(1), "integer64"))){
    warning(sprintf("Coercing column %s from int64 to double", names(df)[i]), call. = FALSE)
    getNamespace("bit64")
    df[[i]] <- as.double(df[[i]])
  }
  df
}

normalize_format_spec <- function(format_spec, formats) {
  spec_arg <- deparse1(substitute(format_spec))

  lapply(format_spec, function(spec) {
    if (is.character(spec)) {
      stopifnot(!is.null(names(formats)))
      ids <- match(spec, c(names(formats), NA_character_))
      if (anyNA(ids))
        stop("not all formats used in '", spec_arg, "' are defined in 'formats'")

      ids[ids > length(formats)] <- 0L  # replace NAs ins spec with 0

      attributes(ids) <- attributes(spec)  # makes ids a matrix if spec is
      ids
    } else {
      if (!isTRUE(checkmate::check_integerish(spec, lower = 0, upper = length(formats))))
        stop("not all formats used in '", spec_arg, "' are defined in 'formats'")
      if (!is.integer(spec)) {
        spec <- round(spec)
        storage.mode(spec) <- "integer"
      }
      if (anyNA(spec)) {
        spec[is.na(spec)] <- 0L
      }
      spec
    }
  })
}

#' Fix Formats used for Date/Date-Time Cols
#'
#' Dates and Date-Times are store as numbers in Excel. What makes them
#' Dates/Date-Times is simply their formatting. If a cell is to be formatted by
#' a format which does not set the \code{"num_format"} property, the number will
#' not be correctly formatted.
#'
#' This functions creates copies of all such \code{formats} without the
#' \code{"num_format"} property set, for cols of type \code{what} according to
#' the data frames in \code{x} and the matrices in \code{format_mat}. These
#' copies will have \code{"num_format"} set to \code{num_format}. Additionally,
#' \code{format_mat} is updated to refer to those newly created formats.
#'
#' @returns a list with updated \code{formats} and \code{format_mat} objects.
#'
#' @noRd
fix_formats <- function(x, formats, format_mat, what, num_format) {
  formats2change <- unique(unlist(lapply(seq_along(x), function(i) {
    df <- x[[i]]
    mat <- format_mat[[i]]
    formats2change <- unique(as.vector(mat[, vapply(df, inherits, NA, what = what)]))
    formats2change <- setdiff(formats2change, 0L)
    formats2change[vapply(formats[formats2change], function(format) is.null(format[["num_format"]]), NA)]
  })))

  old_formats_len <- length(formats)

  formats <- c(
    formats,
    lapply(formats2change, function(i) {
      format <- formats[[i]]
      format[["num_format"]] <- num_format
      format
    })
  )

  format_mat <- lapply(seq_along(format_mat), function(i) {
    df <- x[[i]]
    mat <- format_mat[[i]]

    for (j in which(vapply(df, inherits, NA, what = what))) {
      rows2replace <- mat[, j] %in% formats2change
      new_format_ids <- match(mat[rows2replace, j], formats2change) + old_formats_len
      mat[rows2replace, j] <- new_format_ids
    }
    mat
  })

  list(
    formats = formats,
    format_mat = format_mat
  )
}

#' Create a New LXW Cell Format
#'
#' This function creates a new format object which can be used as an element of
#' the \code{formats} argument of \code{\link{write_xlsx}}. Some arguments
#' accept specific integer values only. Those values and their meanings are
#' given by the \code{lxw_format_*} objects.
#'
#' Please see the documentation of
#' \href{https://libxlsxwriter.github.io/working_with_formats.html}{libxlsxwriter}
#' for more details on the various formatting options.
#'
#' @param ... must not be used.
#' @param font_name (string) the name of the font.
#' @param font_size (number) the font size.
#' @param font_color (int or string) the font color.
#' @param bold (boolean) should the font be bold?
#' @param italic (boolean) should the font be italic?
#' @param underline (int) one of the integers in \code{lxw_format_underlines}.
#' @param font_strikeout (boolean) should the font be striked-out?
#' @param font_script (int) one of the integers in \code{lxw_format_scripts}.
#' @param num_format (string) the number format string.
#' @param unlocked (boolean) should the cell be unlocked?
#' @param hidden (boolean) should the formula be hidden?
#' @param halign (int) one of the integers in \code{lxw_format_halignments}.
#' @param valign (int) one of the integers in \code{lxw_format_valignments}.
#' @param rotation (int) an integer in the range -90 to 90, or the value 270.
#' @param text_wrap (boolean) should text wrapping be enabled for the cell?
#' @param indent (int) the indent level.
#' @param shrink (boolean) should the text be shrunken to fit the cell?
#' @param pattern (int) one of the integers in \code{lxw_format_patterns}.
#' @param bg_color (int or string) the cell pattern background color.
#' @param fg_color (int or string) the cell pattern foreground color.
#' @param border (int) one of the integers in \code{lxw_format_borders}.
#' @param bottom,top,left,right (int) one of the integers in \code{lxw_format_borders}.
#' @param border_color (int or string) the border color.
#' @param bottom_color,top_color,left_color,right_color (int or string) the border color.
#'
#' @section Colors: All colors can either be given (directly) as an RGB int value
#' in the range \code{0x000000} to \code{0xFFFFFF}, or as a string understood by
#' \code{\link[grDevices]{col2rgb}}, i.e. typically a color name as returned by
#' \code{\link[grDevices]{colors}}.
#'
#' @returns An object of class \code{lxw_format}.
#' @export
new_format <- function(..., font_name = NULL, font_size = NULL, font_color = NULL,
                       bold = NULL, italic = NULL, underline = NULL, font_strikeout = NULL,
                       font_script = NULL, num_format = NULL, unlocked = NULL, hidden = NULL,
                       halign = NULL, valign = NULL, rotation = NULL, text_wrap = NULL,
                       indent = NULL, shrink = NULL, pattern = NULL, bg_color = NULL,
                       fg_color = NULL, border = NULL, bottom = NULL, top = NULL, left = NULL,
                       right = NULL, border_color = NULL, bottom_color = NULL, top_color = NULL,
                       left_color = NULL, right_color = NULL) {
  stopifnot(!length(list(...)))
  checkmate::assert_string(font_name, null.ok = TRUE)
  checkmate::assert_number(font_size, lower = 0, finite = TRUE, null.ok = TRUE)
  if (!is.null(font_size)) font_size <- as.double(font_size)
  font_color <- process_color(font_color)
  checkmate::assert_flag(bold, null.ok = TRUE)
  checkmate::assert_flag(italic, null.ok = TRUE)
  underline <- checkmate::assert_int(underline, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(underline, unlist(lxw_format_underlines))
  checkmate::assert_flag(font_strikeout, null.ok = TRUE)
  font_script <- checkmate::assert_int(font_script, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(font_script, unlist(lxw_format_scripts))
  checkmate::assert_string(num_format, null.ok = TRUE)
  checkmate::assert_flag(unlocked, null.ok = TRUE)
  checkmate::assert_flag(hidden, null.ok = TRUE)
  halign <- checkmate::assert_int(halign, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(halign, unlist(lxw_format_halignments))
  valign <- checkmate::assert_int(valign, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(valign, unlist(lxw_format_valignments))
  checkmate::assert(
    checkmate::check_int(rotation, lower = -90, upper = 90, null.ok = TRUE),
    checkmate::check_int(rotation, lower = 270, upper = 270, null.ok = TRUE)
  )
  if (!is.null(rotation)) rotation <- as.integer(round(rotation))
  checkmate::assert_flag(text_wrap, null.ok = TRUE)
  indent <- checkmate::assert_int(indent, lower = 0, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_flag(shrink, null.ok = TRUE)
  checkmate::assert_flag(font_strikeout, null.ok = TRUE)
  pattern <- checkmate::assert_int(pattern, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(pattern, unlist(lxw_format_patterns))
  bg_color <- process_color(bg_color)
  fg_color <- process_color(fg_color)
  border <- checkmate::assert_int(border, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(border, unlist(lxw_format_borders))
  bottom <- checkmate::assert_int(bottom, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(bottom, unlist(lxw_format_borders))
  top <- checkmate::assert_int(top, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(top, unlist(lxw_format_borders))
  left <- checkmate::assert_int(left, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(left, unlist(lxw_format_borders))
  right <- checkmate::assert_int(right, null.ok = TRUE, coerce = TRUE)
  checkmate::assert_subset(right, unlist(lxw_format_borders))
  border_color <- process_color(border_color)
  bottom_color <- process_color(bottom_color)
  top_color <- process_color(top_color)
  left_color <- process_color(left_color)
  right_color <- process_color(right_color)

  l <- as.list(environment())
  structure(
    l[!vapply(l, is.null, NA)],
    class = "lxw_format"
  )
}

#' @rdname new_format
#' @export
lxw_format_underlines <- list(
  LXW_UNDERLINE_NONE = 0L,
  LXW_UNDERLINE_SINGLE = 1L,
  LXW_UNDERLINE_DOUBLE = 2L,
  LXW_UNDERLINE_SINGLE_ACCOUNTING = 3L,
  LXW_UNDERLINE_DOUBLE_ACCOUNTING = 4L
)

#' @rdname new_format
#' @export
lxw_format_scripts <- list(
  LXW_FONT_SUPERSCRIPT = 1L,
  LXW_FONT_SUBSCRIPT = 2L
)

#' @rdname new_format
#' @export
lxw_format_halignments <- list(
  LXW_ALIGN_NONE = 0L,
  LXW_ALIGN_LEFT = 1L,
  LXW_ALIGN_CENTER = 2L,
  LXW_ALIGN_RIGHT = 3L,
  LXW_ALIGN_FILL = 4L,
  LXW_ALIGN_JUSTIFY = 5L,
  LXW_ALIGN_CENTER_ACROSS = 6L,
  LXW_ALIGN_DISTRIBUTED = 7L
)

#' @rdname new_format
#' @export
lxw_format_valignments <- list(
  LXW_ALIGN_VERTICAL_TOP = 8L,
  LXW_ALIGN_VERTICAL_BOTTOM = 9L,
  LXW_ALIGN_VERTICAL_CENTER = 10L,
  LXW_ALIGN_VERTICAL_JUSTIFY = 11L,
  LXW_ALIGN_VERTICAL_DISTRIBUTED = 12L
)

#' @rdname new_format
#' @export
lxw_format_patterns <- list(
  LXW_PATTERN_NONE = 0L,
  LXW_PATTERN_SOLID = 1L,
  LXW_PATTERN_MEDIUM_GRAY = 2L,
  LXW_PATTERN_DARK_GRAY = 3L,
  LXW_PATTERN_LIGHT_GRAY = 4L,
  LXW_PATTERN_DARK_HORIZONTAL = 5L,
  LXW_PATTERN_DARK_VERTICAL = 6L,
  LXW_PATTERN_DARK_DOWN = 7L,
  LXW_PATTERN_DARK_UP = 8L,
  LXW_PATTERN_DARK_GRID = 9L,
  LXW_PATTERN_DARK_TRELLIS = 10L,
  LXW_PATTERN_LIGHT_HORIZONTAL = 11L,
  LXW_PATTERN_LIGHT_VERTICAL = 12L,
  LXW_PATTERN_LIGHT_DOWN = 13L,
  LXW_PATTERN_LIGHT_UP = 14L,
  LXW_PATTERN_LIGHT_GRID = 15L,
  LXW_PATTERN_LIGHT_TRELLIS = 16L,
  LXW_PATTERN_GRAY_125 = 17L,
  LXW_PATTERN_GRAY_0625 = 18L
)

#' @rdname new_format
#' @export
lxw_format_borders <- list(
  LXW_BORDER_NONE = 0L,
  LXW_BORDER_THIN = 1L,
  LXW_BORDER_MEDIUM = 2L,
  LXW_BORDER_DASHED = 3L,
  LXW_BORDER_DOTTED = 4L,
  LXW_BORDER_THICK = 5L,
  LXW_BORDER_DOUBLE = 6L,
  LXW_BORDER_HAIR = 7L,
  LXW_BORDER_MEDIUM_DASHED = 8L,
  LXW_BORDER_DASH_DOT = 9L,
  LXW_BORDER_MEDIUM_DASH_DOT = 10L,
  LXW_BORDER_DASH_DOT_DOT = 11L,
  LXW_BORDER_MEDIUM_DASH_DOT_DOT = 12L,
  LXW_BORDER_SLANT_DASH_DOT = 13L
)

#' Create a New LXW Comment
#'
#' This function creates a new comment object which can be used as an element of
#' the \code{comments} argument of \code{\link{write_xlsx}}.
#'
#' Please see the documentation of
#' \href{https://libxlsxwriter.github.io/structlxw__comment__options.html}{libxlsxwriter}
#' for more details on the various options.
#'
#' @param comment (string) the comment.
#' @param ... must not be used.
#' @param author (string) the author of the comment.
#' @param visible (boolean) should the comment be visible when the worksheet is opened?
#' @param width,height (int) width/height of the comment box in pixels.
#' @param x_scale,y_scale (number) width/height of the comment box as a factor of the default.
#' @param color (int or string) the background color of comment box.
#' @param font_name (string) the name of the font.
#' @param font_size (number) the font size.
#' @param start_row,start_col (int) row/col where the comment will appear.
#' @param x_offset,y_offset (int) offset from the left/top of the cell in pixels.
#'
#' @section Colors: \code{color} can either be given (directly) as an RGB int value
#' in the range \code{0x000000} to \code{0xFFFFFF}, or as a string understood by
#' \code{\link[grDevices]{col2rgb}}, i.e. typically a color name as returned by
#' \code{\link[grDevices]{colors}}.
#'
#' @returns An object of class \code{lxw_comment}.
#' @export
new_comment <- function(comment, ..., author = NULL, visible = NULL,
                        width = NULL, height = NULL, x_scale = NULL,
                        y_scale = NULL, color = NULL, font_name = NULL,
                        font_size = NULL, start_row = NULL, start_col = NULL,
                        x_offset = NULL, y_offset = NULL) {
  checkmate::assert_string(comment, null.ok = TRUE)
  stopifnot(!length(list(...)))
  checkmate::assert_string(author, null.ok = TRUE)
  checkmate::assert_flag(visible, null.ok = TRUE)
  width <- checkmate::assert_int(width, null.ok = TRUE, lower = 0, coerce = TRUE)
  height <- checkmate::assert_int(height, null.ok = TRUE, lower = 0, coerce = TRUE)
  checkmate::assert_number(x_scale, lower = 0, finite = TRUE, null.ok = TRUE)
  if (!is.null(x_scale)) x_scale <- as.double(x_scale)
  checkmate::assert_number(y_scale, lower = 0, finite = TRUE, null.ok = TRUE)
  if (!is.null(y_scale)) y_scale <- as.double(y_scale)
  color <- process_color(color)
  checkmate::assert_string(font_name, null.ok = TRUE)
  checkmate::assert_number(font_size, lower = 0, finite = TRUE, null.ok = TRUE)
  if (!is.null(font_size)) font_size <- as.double(font_size)
  start_row <- checkmate::assert_int(start_row, null.ok = TRUE, lower = 0, coerce = TRUE)
  start_col <- checkmate::assert_int(start_col, null.ok = TRUE, lower = 0, coerce = TRUE)
  x_offset <- checkmate::assert_int(x_offset, null.ok = TRUE, coerce = TRUE)
  y_offset <- checkmate::assert_int(y_offset, null.ok = TRUE, coerce = TRUE)

  l <- as.list(environment())
  structure(
    l[!vapply(l, is.null, NA)],
    class = "lxw_comment"
  )
}

process_color <- function(col) {
  checkmate::assert(
    checkmate::check_int(col, lower = 0, upper = strtoi("0xFFFFFF"), null.ok = TRUE),
    checkmate::check_string(col, null.ok = TRUE)
  )

  if (is.null(col)) {
    col
  } else if (is.numeric(col)) {
    as.integer(round(col))
  } else {
    color2int(col)
  }
}

color2int <- function(col) {
  hex <- do.call(grDevices::rgb, c(as.data.frame(t(grDevices::col2rgb(col))),
                                   list(maxColorValue = 255L)))
  hex <- sub("#", "0x", hex, fixed = TRUE)
  res <- strtoi(hex, base = 16L)
  attributes(res) <- attributes(col)
  res
}

#' @rdname write_xlsx
#' @param ... must not be used.
#' @param title,subject,author,manager,company,category,keywords,comment,status,hyperlink_base,created
#' scalar property values. All of them are optional.
#' @export
properties <- function(..., title, subject, author, manager, company, category,
                       keywords, comment, status, hyperlink_base, created) {
  stopifnot(!length(list(...)))
  l <- as.list(environment())
  l[!vapply(l, identical, NA, y = quote(expr =))]
}
