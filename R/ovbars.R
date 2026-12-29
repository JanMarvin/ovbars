#' `ovbars` allows to parse the OVBA file `vbaProject.bin` which contains
#' macro variables in Office Open XML files
#'
#' `ovbar_out()`: Returns a list of macro sources found in the vba binary.
#' `ovbar_meta()`: Returns a list of additional meta data of directories found
#' in the vba binary. The latter is probably not useful for the user.
#'
#' The input can be a `vbaProject.bin` or a binary xls file, of which the macros
#' are a part.
#' @name ovba
#' @param name the path to the input file
#' @returns A named list with character strings. The list is sorted alphabetically.
#' @useDynLib ovbars, .registration = TRUE
#' @export
ovbar_out <- function(name) {
  .Call(C_ovbars_read, path.expand(name), FALSE)
}

#' @rdname ovba
#' @export
ovbar_meta <- function(name) {
  .Call(C_ovbars_read, path.expand(name), TRUE)
}
