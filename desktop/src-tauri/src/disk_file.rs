//! Single files that a document is saved back to. The page can read or write a file only after the
//! user chose it in a system dialog that this process draws, or inside a connected folder:
//!
//! - `disk_file_open` and a connected folder (`disk.rs`) allow reading;
//! - `disk_file_save_as` and a Yes in `disk_file_allow`, which names the full path, allow writing.
//!
//! Permissions last until the app closes and are kept here, never by the page. A path is compared
//! with them before the disk is touched: on Windows, even looking for `\\server\share\file` signs
//! in to that server. Every call then resolves the path again, so a link that appears later cannot
//! lead to another file. Only Office packages can be written, under the extension they already
//! have, and a write replaces the whole file: a temporary file beside it is written, flushed and
//! put in its place. There is no command to delete, append to or create a file outside the Save
//! dialog.
use crate::disk::DiskAccess;
use serde::Serialize;
use std::{
    collections::HashSet,
    fs,
    io::{Read, Write},
    path::{Component, Path, PathBuf},
    sync::{Arc, Mutex},
    time::UNIX_EPOCH,
};
use tauri::ipc::{InvokeBody, Request, Response};

const LIMIT: u64 = 32 * 1024 * 1024;
/// What Save can write: the formats of the four editors.
const OFFICE: [&str; 21] = [
    "docx", "docm", "dotx", "dotm", "xlsx", "xlsm", "xltx", "xltm", "xlam", "pptx", "pptm", "ppsx",
    "ppsm", "potx", "potm", "ppam", "vsdx", "vsdm", "vstx", "vstm", "vssx",
];
/// What Open offers besides: files that become a separate copy in the library.
const IMPORTS: [&str; 16] = [
    "xlsb", "xls", "xla", "doc", "rtf", "odt", "ott", "fodt", "pdf", "csv", "tsv", "ods", "ots",
    "fods", "ppt", "odp",
];

#[derive(Default)]
struct Files {
    read: HashSet<PathBuf>,
    write: HashSet<PathBuf>,
}
#[derive(Default, Clone)]
pub struct FileAccess(Arc<Mutex<Files>>);

#[derive(Serialize)]
pub struct Picked {
    name: String,
    path: String,
}
#[derive(Serialize, PartialEq, Clone, Copy, Debug)]
pub struct Stamp {
    size: u64,
    modified: u64,
}

fn failed(error: impl ToString) -> String {
    error.to_string()
}
fn io_failed(error: std::io::Error) -> String {
    match error.kind() {
        std::io::ErrorKind::NotFound => "missing".into(),
        _ => error.to_string(),
    }
}
fn extension(path: &Path) -> String {
    path.extension()
        .map(|value| value.to_string_lossy().to_lowercase())
        .unwrap_or_default()
}
fn picked(path: &Path) -> Picked {
    Picked {
        name: path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default(),
        path: path.to_string_lossy().into_owned(),
    }
}
fn stamp(path: &Path) -> Result<Stamp, String> {
    let meta = fs::metadata(path).map_err(io_failed)?;
    if !meta.is_file() {
        return Err("missing".into());
    }
    let modified = meta
        .modified()
        .map_err(failed)?
        .duration_since(UNIX_EPOCH)
        .map(|age| age.as_millis() as u64)
        .unwrap_or_default();
    Ok(Stamp {
        size: meta.len(),
        modified,
    })
}
/// The real path of a file the Save dialog returned, which may not exist yet.
fn resolve_new(path: &Path) -> Result<PathBuf, String> {
    if path.exists() {
        return fs::canonicalize(path).map_err(io_failed);
    }
    let folder = path.parent().ok_or("missing")?;
    let name = path.file_name().ok_or("missing")?;
    Ok(fs::canonicalize(folder).map_err(io_failed)?.join(name))
}
impl FileAccess {
    fn allow(&self, path: &Path, write: bool) -> Result<(), String> {
        let mut files = self.0.lock().map_err(failed)?;
        files.read.insert(path.to_path_buf());
        if write {
            files.write.insert(path.to_path_buf());
        }
        Ok(())
    }
    fn may_write(&self, path: &Path) -> Result<bool, String> {
        Ok(self.0.lock().map_err(failed)?.write.contains(path))
    }
    /// The real path of a file that may be read, or `denied` without saying whether it exists.
    fn readable(&self, folders: &DiskAccess, path: &str) -> Result<PathBuf, String> {
        let raw = Path::new(path);
        let known = |path: &Path| -> Result<bool, String> {
            Ok(self.0.lock().map_err(failed)?.read.contains(path)
                || folders
                    .0
                    .lock()
                    .map_err(failed)?
                    .iter()
                    .any(|root| path.starts_with(root)))
        };
        // The dialogs and the folder scan hand out real paths, so an allowed one is known as it is.
        if raw.components().any(|part| part == Component::ParentDir) || !known(raw)? {
            return Err("denied".into());
        }
        let real = fs::canonicalize(raw).map_err(io_failed)?;
        if known(&real)? {
            Ok(real)
        } else {
            Err("denied".into())
        }
    }
}

/// Puts `temporary` in the place of `path`. A renamed file would bring the folder's access rules;
/// Windows has a call for this that keeps those of the file it replaces, and its creation date.
#[cfg(windows)]
fn take_place(temporary: &Path, path: &Path, exists: bool) -> std::io::Result<()> {
    use std::{ffi::c_void, os::windows::ffi::OsStrExt, ptr::null};
    #[link(name = "kernel32")]
    extern "system" {
        fn ReplaceFileW(
            replaced: *const u16,
            replacement: *const u16,
            backup: *const u16,
            flags: u32,
            exclude: *const c_void,
            reserved: *const c_void,
        ) -> i32;
    }
    if !exists {
        return fs::rename(temporary, path);
    }
    let wide = |path: &Path| -> Vec<u16> { path.as_os_str().encode_wide().chain([0]).collect() };
    let (replaced, replacement) = (wide(path), wide(temporary));
    // SAFETY: both names end in a zero and outlive the call; the other pointers may be null.
    let done = unsafe {
        ReplaceFileW(replaced.as_ptr(), replacement.as_ptr(), null(), 0, null(), null())
    };
    if done != 0 {
        return Ok(());
    }
    let error = std::io::Error::last_os_error();
    // Without a backup name, a failure half way can leave only the temporary file. File systems
    // that do not know the call (1: invalid function, 50: not supported) have no such rules.
    if !path.exists() || matches!(error.raw_os_error(), Some(1 | 50)) {
        return fs::rename(temporary, path);
    }
    Err(error)
}
#[cfg(not(windows))]
fn take_place(temporary: &Path, path: &Path, _exists: bool) -> std::io::Result<()> {
    fs::rename(temporary, path)
}

/// Writes a temporary file beside `path` and puts it in its place, or leaves `path` alone.
fn replace(path: &Path, bytes: &[u8], expected: Option<Stamp>) -> Result<Stamp, String> {
    let current = fs::metadata(path).ok();
    if current.as_ref().is_some_and(|meta| meta.permissions().readonly()) {
        return Err("The file is read-only.".into());
    }
    let name = path.file_name().ok_or("missing")?.to_string_lossy();
    let folder = path.parent().ok_or("missing")?;
    let mut created = None;
    for attempt in 0..100 {
        let temporary = folder.join(format!(".{name}.{}-{attempt}.tmp", std::process::id()));
        match fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&temporary)
        {
            Ok(file) => {
                created = Some((file, temporary));
                break;
            }
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(io_failed(error)),
        }
    }
    let (mut file, temporary) = created.ok_or("Could not create a temporary file.")?;
    let result = (|| {
        file.write_all(bytes).map_err(failed)?;
        if let Some(meta) = &current {
            file.set_permissions(meta.permissions()).map_err(failed)?;
        }
        file.sync_all().map_err(failed)?;
        drop(file);
        if let Some(expected) = expected {
            if stamp(path)? != expected {
                return Err("changed".into());
            }
        }
        take_place(&temporary, path, current.is_some()).map_err(io_failed)?;
        stamp(path)
    })();
    if result.is_err() {
        let _ = fs::remove_file(&temporary);
    }
    result
}

async fn blocking<T: Send + 'static>(
    work: impl FnOnce() -> Result<T, String> + Send + 'static,
) -> Result<T, String> {
    tauri::async_runtime::spawn_blocking(work)
        .await
        .map_err(failed)?
}

#[tauri::command]
pub async fn disk_file_open(state: tauri::State<'_, FileAccess>) -> Result<Vec<Picked>, String> {
    let access = state.inner().clone();
    blocking(move || {
        let all: Vec<&str> = OFFICE.iter().chain(IMPORTS.iter()).copied().collect();
        let files = rfd::FileDialog::new()
            .set_title("Open")
            .add_filter("Office files", &all)
            .pick_files()
            .unwrap_or_default();
        let mut result = Vec::new();
        for file in files {
            let path = fs::canonicalize(file).map_err(io_failed)?;
            access.allow(&path, false)?;
            result.push(picked(&path));
        }
        Ok(result)
    })
    .await
}
#[tauri::command]
pub async fn disk_file_save_as(
    state: tauri::State<'_, FileAccess>,
    name: String,
    extension: String,
) -> Result<Option<Picked>, String> {
    if !OFFICE.contains(&extension.as_str()) {
        return Err("Choose an Office file type.".into());
    }
    let access = state.inner().clone();
    blocking(move || {
        let Some(path) = rfd::FileDialog::new()
            .set_title("Save as")
            .set_file_name(name)
            .add_filter(format!(".{extension} file"), &[extension.as_str()])
            .save_file()
        else {
            return Ok(None);
        };
        let path = resolve_new(&path)?;
        // The page reports another extension to the user; it never gets to write that file.
        if self::extension(&path) == extension {
            access.allow(&path, true)?;
        }
        Ok(Some(picked(&path)))
    })
    .await
}
#[tauri::command]
pub async fn disk_file_stat(
    state: tauri::State<'_, FileAccess>,
    folders: tauri::State<'_, DiskAccess>,
    path: String,
) -> Result<Stamp, String> {
    let (access, folders) = (state.inner().clone(), folders.inner().clone());
    blocking(move || stamp(&access.readable(&folders, &path)?)).await
}
#[tauri::command]
pub async fn disk_file_read(
    state: tauri::State<'_, FileAccess>,
    folders: tauri::State<'_, DiskAccess>,
    path: String,
) -> Result<Response, String> {
    let (access, folders) = (state.inner().clone(), folders.inner().clone());
    let bytes = blocking(move || {
        let mut bytes = Vec::new();
        fs::File::open(access.readable(&folders, &path)?)
            .map_err(io_failed)?
            .take(LIMIT + 1)
            .read_to_end(&mut bytes)
            .map_err(failed)?;
        if bytes.len() as u64 > LIMIT {
            return Err("Choose a file smaller than 32 MB.".into());
        }
        Ok(bytes)
    })
    .await?;
    Ok(Response::new(bytes))
}
#[tauri::command]
pub async fn disk_file_allowed(
    state: tauri::State<'_, FileAccess>,
    path: String,
) -> Result<bool, String> {
    let access = state.inner().clone();
    access.may_write(Path::new(&path))
}
/// Asks the user, in a system dialog with the full path, whether Office may write this file.
#[tauri::command]
pub async fn disk_file_allow(
    state: tauri::State<'_, FileAccess>,
    path: String,
) -> Result<bool, String> {
    let access = state.inner().clone();
    blocking(move || {
        let path = PathBuf::from(path);
        if !OFFICE.contains(&extension(&path).as_str()) {
            return Err("denied".into());
        }
        let answer = rfd::MessageDialog::new()
            .set_level(rfd::MessageLevel::Warning)
            .set_title("Save changes to this file?")
            .set_description(format!(
                "OOXML Office wants to save your changes to:\n\n{}\n\nIf you choose Yes, Save writes this file until you close the app.",
                path.display()
            ))
            .set_buttons(rfd::MessageButtons::YesNo)
            .show();
        // The disk is not touched before the answer, so the page learns nothing without it.
        if answer != rfd::MessageDialogResult::Yes {
            return Ok(false);
        }
        // A link would write another file than the one the dialog named.
        if fs::canonicalize(&path).map_err(io_failed)? != path || !path.is_file() {
            return Err("denied".into());
        }
        access.allow(&path, true)?;
        Ok(true)
    })
    .await
}
fn header(request: &Request<'_>, name: &str) -> Option<String> {
    Some(request.headers().get(name)?.to_str().ok()?.to_owned())
}
/// The body is the file's new content; the headers name the path and the stamp it must still have.
#[tauri::command]
pub async fn disk_file_write(
    request: Request<'_>,
    state: tauri::State<'_, FileAccess>,
) -> Result<Stamp, String> {
    let InvokeBody::Raw(bytes) = request.body() else {
        return Err("Send the file as bytes.".into());
    };
    let bytes = bytes.clone();
    let path = decode(&header(&request, "x-disk-path").ok_or("missing")?)?;
    let number = |name: &str| header(&request, name).and_then(|value| value.parse().ok());
    let expected = match (number("x-disk-size"), number("x-disk-modified")) {
        (Some(size), Some(modified)) => Some(Stamp { size, modified }),
        _ => None,
    };
    let access = state.inner().clone();
    blocking(move || {
        let path = PathBuf::from(path);
        // Compared as it is first, then again once links are followed.
        if !access.may_write(&path)? {
            return Err("denied".into());
        }
        let path = resolve_new(&path)?;
        if !access.may_write(&path)? || !OFFICE.contains(&extension(&path).as_str()) {
            return Err("denied".into());
        }
        replace(&path, &bytes, expected)
    })
    .await
}
/// Undoes `encodeURIComponent`, which keeps a path inside the characters a header can hold.
fn decode(value: &str) -> Result<String, String> {
    let raw = value.as_bytes();
    let mut bytes = Vec::with_capacity(raw.len());
    let mut index = 0;
    while index < raw.len() {
        if raw[index] == b'%' {
            let digits = value.get(index + 1..index + 3).ok_or("denied")?;
            bytes.push(u8::from_str_radix(digits, 16).map_err(failed)?);
            index += 3;
        } else {
            bytes.push(raw[index]);
            index += 1;
        }
    }
    String::from_utf8(bytes).map_err(failed)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn folder(name: &str) -> PathBuf {
        let dir = std::env::temp_dir().join(format!("ooxml-file-{name}-{}", std::process::id()));
        let _ = fs::remove_dir_all(&dir);
        fs::create_dir_all(&dir).unwrap();
        fs::canonicalize(dir).unwrap()
    }

    #[test]
    fn reads_only_chosen_files_and_connected_folders() {
        let dir = folder("scope");
        let (chosen, other) = (dir.join("brief.docx"), dir.join("other.docx"));
        fs::write(&chosen, b"one").unwrap();
        fs::write(&other, b"two").unwrap();
        let (access, folders) = (FileAccess::default(), DiskAccess::default());
        assert_eq!(
            access.readable(&folders, chosen.to_str().unwrap()),
            Err("denied".into())
        );
        access.allow(&chosen, false).unwrap();
        assert!(access.readable(&folders, chosen.to_str().unwrap()).is_ok());
        assert!(!access.may_write(&chosen).unwrap());
        assert!(access.readable(&folders, other.to_str().unwrap()).is_err());
        // A path that does not exist gets the same answer as one that was not chosen.
        let absent = dir.join("absent.docx");
        assert_eq!(
            access.readable(&folders, absent.to_str().unwrap()),
            Err("denied".into())
        );
        folders.0.lock().unwrap().insert(dir.clone());
        assert!(access.readable(&folders, other.to_str().unwrap()).is_ok());
        let above = dir.join("..").join("elsewhere.docx");
        assert_eq!(
            access.readable(&folders, above.to_str().unwrap()),
            Err("denied".into())
        );
        fs::remove_file(&chosen).unwrap();
        assert_eq!(
            access.readable(&folders, chosen.to_str().unwrap()),
            Err("missing".into())
        );
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn replaces_a_file_only_when_it_is_still_the_expected_one() {
        let dir = folder("replace");
        let path = dir.join("brief.docx");
        fs::write(&path, b"one").unwrap();
        let first = stamp(&path).unwrap();
        let stale = Stamp { size: 99, ..first };
        assert_eq!(replace(&path, b"two", Some(stale)), Err("changed".into()));
        assert_eq!(fs::read(&path).unwrap(), b"one");
        let next = replace(&path, b"three", Some(first)).unwrap();
        assert_eq!(next.size, 5);
        assert_eq!(fs::read(&path).unwrap(), b"three");
        let created = dir.join("new.docx");
        replace(&created, b"new", None).unwrap();
        assert_eq!(fs::read(&created).unwrap(), b"new");
        // No temporary file is left behind, whatever happened.
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 2);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    #[cfg(windows)]
    fn keeps_the_access_rules_of_the_file_it_replaces() {
        let dir = folder("rules");
        let path = dir.join("brief.docx");
        fs::write(&path, b"one").unwrap();
        let plain = path.to_str().unwrap().trim_start_matches(r"\\?\").to_owned();
        let icacls = |args: &[&str]| {
            let output = std::process::Command::new("icacls").arg(&plain).args(args).output();
            String::from_utf8_lossy(&output.unwrap().stdout).into_owned()
        };
        // *S-1-5-32-545 is the Users group in every language; the folder does not name it here.
        icacls(&["/grant", "*S-1-5-32-545:(RX)"]);
        let before = icacls(&[]);
        replace(&path, b"two", None).unwrap();
        assert_eq!(fs::read(&path).unwrap(), b"two");
        assert_eq!(icacls(&[]), before);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn keeps_a_read_only_file() {
        let dir = folder("read-only");
        let path = dir.join("brief.docx");
        fs::write(&path, b"one").unwrap();
        let mut permissions = fs::metadata(&path).unwrap().permissions();
        permissions.set_readonly(true);
        fs::set_permissions(&path, permissions.clone()).unwrap();
        assert!(replace(&path, b"two", None).is_err());
        assert_eq!(fs::read(&path).unwrap(), b"one");
        #[allow(clippy::permissions_set_readonly_false)]
        permissions.set_readonly(false);
        fs::set_permissions(&path, permissions).unwrap();
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn decodes_a_path_from_its_header() {
        assert_eq!(
            decode("C%3A%5CR%C3%A9sum%C3%A9%20%231.docx").unwrap(),
            "C:\\R\u{e9}sum\u{e9} #1.docx"
        );
        assert!(decode("%G1").is_err());
        assert!(decode("%2").is_err());
    }
}
