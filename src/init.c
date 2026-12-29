#include <stddef.h>
#include <R.h>
#include <Rinternals.h>
#include <R_ext/Rdynload.h>

/* the functions of src/rust/src/lib.rs */
typedef struct Items Items;

Items *ovbars_read(const char *path, int meta);
void ovbars_free(Items *items);
size_t ovbars_length(const Items *items);
const char *ovbars_text(const Items *items, size_t index, int what, size_t *size);

static void finalize_items(SEXP ptr) {
    Items *items = (Items *)R_ExternalPtrAddr(ptr);
    if (items != NULL) {
        ovbars_free(items);
        R_ClearExternalPtr(ptr);
    }
}

static SEXP as_charsxp(const Items *items, size_t index, int what) {
    size_t size = 0;
    const char *text = ovbars_text(items, index, what, &size);
    return Rf_mkCharLenCE(text, (int)size, CE_UTF8);
}

SEXP C_ovbars_read(SEXP name, SEXP meta) {
    if (!Rf_isString(name) || XLENGTH(name) != 1 || STRING_ELT(name, 0) == NA_STRING) {
        Rf_error("`name` has to be a single file name");
    }

    /* the finalizer frees the result even if R fails to allocate memory below */
    SEXP ptr = PROTECT(R_MakeExternalPtr(NULL, R_NilValue, R_NilValue));
    R_RegisterCFinalizer(ptr, finalize_items);

    const char *path = Rf_translateCharUTF8(STRING_ELT(name, 0));
    Items *items = ovbars_read(path, Rf_asLogical(meta) == TRUE);
    R_SetExternalPtrAddr(ptr, items);

    size_t size = 0;
    if (ovbars_text(items, 0, 2, &size) != NULL) {
        SEXP msg = PROTECT(as_charsxp(items, 0, 2));
        Rf_error("%s", Rf_translateChar(msg));
    }

    size_t n = ovbars_length(items);
    SEXP out = PROTECT(Rf_allocVector(VECSXP, (R_xlen_t)n));
    SEXP names = PROTECT(Rf_allocVector(STRSXP, (R_xlen_t)n));
    for (size_t i = 0; i < n; ++i) {
        SET_STRING_ELT(names, (R_xlen_t)i, as_charsxp(items, i, 0));
        SET_VECTOR_ELT(out, (R_xlen_t)i, Rf_ScalarString(as_charsxp(items, i, 1)));
    }
    Rf_setAttrib(out, R_NamesSymbol, names);

    finalize_items(ptr);
    UNPROTECT(3);
    return out;
}

static const R_CallMethodDef CallEntries[] = {
    {"C_ovbars_read", (DL_FUNC) &C_ovbars_read, 2},
    {NULL, NULL, 0}
};

void R_init_ovbars(DllInfo *dll) {
    R_registerRoutines(dll, NULL, CallEntries, NULL, NULL);
    R_useDynamicSymbols(dll, FALSE);
    R_forceSymbols(dll, TRUE);
}
