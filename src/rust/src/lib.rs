use std::collections::BTreeMap;
use std::error::Error;
use std::ffi::{c_char, c_int, CStr};
use std::io::{Cursor, Read, Write};
use std::panic::catch_unwind;
use std::path::Path;

use ovba::{open_project, Project};

/// The result handed to C. It is freed with `ovbars_free()`.
pub struct Items {
    items: Vec<(String, String)>,
    error: Option<String>,
}

// In a binary xls file the project is one folder of the file, `_VBA_PROJECT_CUR`.
// Its content is copied into a file of its own, which has the layout of `vbaProject.bin`.
fn read_project(path: &str) -> Result<Project, Box<dyn Error>> {
    const FOLDER: &str = "/_VBA_PROJECT_CUR";

    let data = std::fs::read(path)?;
    let mut file = cfb::CompoundFile::open(Cursor::new(&data))?;
    if file.is_stream("/VBA/dir") || !file.is_storage(FOLDER) {
        return Ok(open_project(data)?);
    }

    let entries: Vec<_> = file.walk_storage(FOLDER)?.skip(1).collect();
    let mut project = cfb::CompoundFile::create(Cursor::new(Vec::new()))?;
    for entry in entries {
        let target = Path::new("/").join(entry.path().strip_prefix(FOLDER)?);
        if entry.is_storage() {
            project.create_storage(&target)?;
        } else {
            let mut content = Vec::new();
            file.open_stream(entry.path())?.read_to_end(&mut content)?;
            project.create_stream(&target)?.write_all(&content)?;
        }
    }
    project.flush()?;

    Ok(open_project(project.into_inner().into_inner())?)
}

fn read_items(path: &str, meta: bool) -> Result<BTreeMap<String, String>, Box<dyn Error>> {
    let project = read_project(path)?;
    if meta {
        return Ok(project.list()?.into_iter().collect());
    }

    let mut sources = BTreeMap::new();
    for module in &project.modules {
        sources.insert(module.name.clone(), project.module_source(&module.name)?);
    }
    Ok(sources)
}

/// # Safety
/// `path` has to be a string that ends with a zero byte.
#[no_mangle]
pub unsafe extern "C" fn ovbars_read(path: *const c_char, meta: c_int) -> *mut Items {
    let path = CStr::from_ptr(path).to_string_lossy().into_owned();

    let (items, error) = match catch_unwind(|| read_items(&path, meta != 0).map_err(|e| e.to_string())) {
        Ok(Ok(items)) => (items.into_iter().collect(), None),
        Ok(Err(error)) => (Vec::new(), Some(error)),
        Err(_) => (Vec::new(), Some("the file cannot be read".to_string())),
    };

    Box::into_raw(Box::new(Items { items, error }))
}

/// # Safety
/// `items` has to come from `ovbars_read()`.
#[no_mangle]
pub unsafe extern "C" fn ovbars_free(items: *mut Items) {
    drop(Box::from_raw(items));
}

/// # Safety
/// `items` has to come from `ovbars_read()`.
#[no_mangle]
pub unsafe extern "C" fn ovbars_length(items: *const Items) -> usize {
    (*items).items.len()
}

/// The texts do not end with a zero byte, their size is written to `size`.
/// `what` is 0 for the name of an item, 1 for its text and 2 for the error, which
/// is a null pointer if there is none.
///
/// # Safety
/// `items` has to come from `ovbars_read()` and `index` has to be smaller than its length.
#[no_mangle]
pub unsafe extern "C" fn ovbars_text(
    items: *const Items,
    index: usize,
    what: c_int,
    size: *mut usize,
) -> *const c_char {
    let items = &*items;
    let text = match what {
        0 => &items.items[index].0,
        1 => &items.items[index].1,
        _ => match &items.error {
            Some(error) => error,
            None => return std::ptr::null(),
        },
    };
    *size = text.len();
    text.as_ptr().cast()
}
