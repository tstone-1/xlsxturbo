//! The public exception hierarchy, and the helpers that raise it.
//!
//! # Why the classes are built by calling `type()`
//!
//! Every class here has **two or three** bases: an `xlsxturbo`-specific one plus the
//! builtin the same failure raised before the hierarchy existed. That second base is
//! what makes this hierarchy shippable in a minor release -- an existing
//! `except ValueError` around a save keeps working. PyO3's `create_exception!` macro
//! takes a single base, so it cannot express that; calling the `type` metaclass with a
//! bases tuple can, and is `abi3` clean because it is a pure Python-level operation.
//!
//! # Why there is no fallback when the cell is empty
//!
//! [`register`] runs inside `#[pymodule]` initialisation, so the cell is populated
//! before any `#[pyfunction]` in this crate can be called -- there is no ordering in
//! which a raise site observes an empty cell. The raise helpers therefore `expect`
//! rather than degrading to the builtin exception. A silent degradation would be worse
//! than a loud failure: the call would raise `ValueError` instead of
//! `ConfigurationError`, which looks exactly like a correct legacy-compatible raise and
//! would pass every test that only checks the builtin base.
//!
//! See `docs/roadmap-1.0.md`, decision D6, for how this hierarchy was chosen and what
//! it deliberately does not distinguish.

use pyo3::prelude::*;
use pyo3::sync::PyOnceLock;
use pyo3::types::{PyDict, PyTuple, PyType};

/// Report an option that cannot affect the saved workbook.
pub(crate) fn runtime_warning(py: Python<'_>, message: String) -> Result<(), String> {
    py.import("warnings")
        .and_then(|warnings| {
            warnings.call_method1(
                "warn",
                (message, py.get_type::<pyo3::exceptions::PyRuntimeWarning>()),
            )
        })
        .map(|_| ())
        .map_err(|e| format!("Failed to emit warning: {}", e))
}

/// The name the classes report as their `__module__`.
///
/// The compiled extension is `xlsxturbo.xlsxturbo`, but `xlsxturbo/__init__.py`
/// re-exports these names, so `xlsxturbo.ConfigurationError` resolves. Pointing
/// `__module__` at the package rather than the extension makes `repr()` read the way
/// users import it, and makes the classes picklable through that path.
const PUBLIC_MODULE: &str = "xlsxturbo";

/// The exception classes, resolved once during module initialisation.
struct ErrorTypes {
    base: Py<PyType>,
    option: Py<PyType>,
    configuration: Py<PyType>,
    configuration_type: Py<PyType>,
    input_data: Py<PyType>,
    file: Py<PyType>,
    file_permission: Py<PyType>,
    workbook_validation: Py<PyType>,
    frame_overlap: Py<PyType>,
}

static ERRORS: PyOnceLock<ErrorTypes> = PyOnceLock::new();

/// Build one exception class by calling `type(name, bases, {...})`.
fn new_exception_class<'py>(
    py: Python<'py>,
    name: &str,
    bases: &[Bound<'py, PyType>],
    doc: &str,
) -> PyResult<Py<PyType>> {
    let namespace = PyDict::new(py);
    namespace.set_item("__doc__", doc)?;
    namespace.set_item("__module__", PUBLIC_MODULE)?;
    py.get_type::<PyType>()
        .call1((name, PyTuple::new(py, bases)?, namespace))?
        .cast_into::<PyType>()
        .map(Bound::unbind)
        .map_err(PyErr::from)
}

/// Create the exception hierarchy, add it to `module`, and cache it for the raise
/// helpers.
///
/// Called from `#[pymodule]` initialisation. Idempotent: a second call rebuilds the
/// module attributes but keeps the already-cached classes, so the identity a user
/// captured earlier stays valid.
pub(crate) fn register(module: &Bound<'_, PyModule>) -> PyResult<()> {
    let py = module.py();

    let value_error = py.get_type::<pyo3::exceptions::PyValueError>();
    let type_error = py.get_type::<pyo3::exceptions::PyTypeError>();
    let os_error = py.get_type::<pyo3::exceptions::PyOSError>();
    let permission_error = py.get_type::<pyo3::exceptions::PyPermissionError>();

    let base = new_exception_class(
        py,
        "XlsxTurboError",
        &[py.get_type::<pyo3::exceptions::PyException>()],
        "Base class for every exception raised by xlsxturbo.\n\n\
         Catching this catches everything this library raises, and nothing else. Its \
         subclasses also inherit the builtin exception that the same failure raised \
         before this hierarchy existed, so `except ValueError` and `except TypeError` \
         keep working unchanged.",
    )?;
    let base_ty = base.bind(py).clone();

    // The one class that exists purely to be caught. `ConfigurationError` (bad value)
    // and `ConfigurationTypeError` (wrong type) are siblings, so before this a caller
    // who wanted "any bad option" had to catch a tuple -- while `XlsxTurboError` also
    // swept up file and input-data failures, which are not the caller's option at all.
    //
    // Added by reparenting rather than renaming: `ConfigurationError` keeps its name and
    // its `ValueError` base, so no existing `except` clause changes meaning.
    let option = new_exception_class(
        py,
        "OptionError",
        std::slice::from_ref(&base_ty),
        "An option or argument is wrong, whether in value or in type.\n\n\
         The parent of `ConfigurationError` and `ConfigurationTypeError`. Catch this to \
         handle every problem with what the caller passed, without also catching \
         filesystem failures or an unsupported DataFrame.\n\n\
         It adds no builtin base of its own: each subclass keeps the builtin that its \
         failures have always raised, so `except ValueError` and `except TypeError` are \
         unaffected.",
    )?;
    let option_ty = option.bind(py).clone();

    let configuration = new_exception_class(
        py,
        "ConfigurationError",
        &[option_ty.clone(), value_error.clone()],
        "An option or argument has an invalid value.\n\n\
         Raised for an unknown option key, a value outside the accepted set (a bad \
         color, an unparseable cell reference, an unrecognised chart type), and for \
         failures inside the write pipeline that are traceable to an option. An \
         `OptionError`, and also a `ValueError`.",
    )?;
    let configuration_ty = configuration.bind(py).clone();

    let configuration_type = new_exception_class(
        py,
        "ConfigurationTypeError",
        &[option_ty, type_error],
        "An option or argument has the wrong type.\n\n\
         Raised when a value is the wrong Python type rather than the wrong value -- a \
         list where a dict is required, a number where a string is required, a bytes \
         path. An `OptionError`, and also a `TypeError`.",
    )?;

    let input_data = new_exception_class(
        py,
        "InputDataError",
        &[base_ty.clone(), value_error.clone()],
        "The object passed as data is not a supported DataFrame.\n\n\
         Raised when the argument is neither a pandas nor a polars DataFrame, or when \
         it is one but its columns cannot be read.\n\n\
         Also a `ValueError`, not a `TypeError`, because that is what this failure has \
         always raised. `TypeError` is arguably the better fit -- the argument is the \
         wrong kind of object, not a bad value -- but changing it would break existing \
         `except ValueError` handlers, so the builtin base follows history rather than \
         taste. Catch `InputDataError` to get the distinction without the ambiguity.",
    )?;

    let file = new_exception_class(
        py,
        "FileError",
        &[base_ty.clone(), os_error, value_error],
        "A filesystem read or write failed.\n\n\
         Raised when the output workbook cannot be written (missing directory, \
         permissions, no space) or when a CSV input cannot be opened or read. It also \
         carries every workbook rule the underlying writer checks only while \
         serialising -- a chart range naming a sheet that does not exist, for one -- \
         because those failures are reported by the save. Also an \
         `OSError`, which is what makes `except OSError` work, and a `ValueError`, \
         which is what keeps pre-0.19 `except ValueError` handlers working.\n\n\
         `errno` carries the OS error number when the failure had one, so \
         `exc.errno == errno.ENOSPC` distinguishes a full disk from a missing \
         directory without matching on message text. `strerror` and `filename` stay \
         `None` on purpose: setting `filename` makes `OSError` reformat `str()` into \
         `[Errno n] strerror: 'filename'`, discarding this library's message, which \
         already names the path.",
    )?;

    let file_ty = file.bind(py).clone();

    // A subclass, so that nothing changes for a handler that catches `FileError`,
    // `OSError` or `ValueError`. What it adds is the builtin every other Python
    // writer raises for this failure: code moved over from `pandas.to_excel`
    // commonly has `except PermissionError` around the write, to ask the user to
    // close a workbook that is still open in Excel.
    let file_permission = new_exception_class(
        py,
        "FilePermissionError",
        &[file_ty.clone(), permission_error],
        "A filesystem read or write was refused for lack of permission.\n\n\
         Raised in place of a plain `FileError` when the operating system reports \
         `EACCES` or `EPERM`: an output workbook that is open in Excel on Windows, a \
         folder or file the process may not write or read. A `FileError`, and also a \
         `PermissionError`, so `except PermissionError` written around another \
         writer's call keeps working. `errno` is set as on every `FileError`.",
    )?;

    // The docstring is deliberately not phrased as a count of raise sites: that
    // wording went stale twice as pre-checks were added, so `tests/test_errors.py`
    // asserts the subjects rather than the number.
    let workbook_validation = new_exception_class(
        py,
        "WorkbookValidationError",
        &[configuration_ty],
        "The configuration is well-formed, but Excel does not permit it.\n\n\
         Raised by the workbook-level name pre-checks: two sheets claiming the same \
         table name, and a `defined_names` entry colliding with a table name or with \
         a print name `page_setup` defines. Excel requires names to be unique, and \
         each message names the sheet and both names involved. Also raised by the \
         sheet state rules of `sheet_view`: one active sheet, never hidden, and one \
         first tab. Workbook rules the writer only detects \
         while serialising surface as `FileError` instead. A subclass of \
         `ConfigurationError`, and so also a `ValueError`.",
    )?;
    let workbook_validation_ty = workbook_validation.bind(py).clone();

    // Two parents, and the second is history rather than meaning. Naming a sheet
    // twice in `dfs_to_xlsx` reached the writer's save-time check until 1.10.0 and
    // raised `FileError`. Several entries may now share a sheet, and what is left
    // of that failure is this one: a repeated name without a `startrow` puts both
    // frames on row 1. `docs/stability.md` does not let an existing failure change
    // its class before 2.0.0, so an `except FileError` or `except OSError` around
    // that call has to keep catching it.
    let frame_overlap = new_exception_class(
        py,
        "FrameOverlapError",
        &[workbook_validation_ty, file_ty],
        "Two frames on one sheet share a row.\n\n\
         Raised by `dfs_to_xlsx` before anything is written, when two entries that \
         name the same sheet would write to the same rows. The message names both \
         entries and their rows. A `WorkbookValidationError`, because the \
         configuration is well-formed and Excel cannot hold it. Also a `FileError`, \
         for compatibility only: a sheet name used twice raised `FileError` before \
         several frames could share a sheet, and handlers written for that keep \
         working. No file is involved and `errno` is `None`.",
    )?;

    // `get_or_init` rather than `set`: re-importing the extension must not invalidate a
    // class object a caller already holds a reference to. On a second import the classes
    // built above are discarded and the module gets the cached ones, so that `isinstance`
    // against a module attribute always agrees with what the raise helpers construct.
    let cached = ERRORS.get_or_init(py, || ErrorTypes {
        base,
        option,
        configuration,
        configuration_type,
        input_data,
        file,
        file_permission,
        workbook_validation,
        frame_overlap,
    });

    for (name, class) in [
        ("XlsxTurboError", &cached.base),
        ("OptionError", &cached.option),
        ("ConfigurationError", &cached.configuration),
        ("ConfigurationTypeError", &cached.configuration_type),
        ("InputDataError", &cached.input_data),
        ("FileError", &cached.file),
        ("FilePermissionError", &cached.file_permission),
        ("WorkbookValidationError", &cached.workbook_validation),
        ("FrameOverlapError", &cached.frame_overlap),
    ] {
        module.add(name, class.bind(py).clone())?;
    }

    Ok(())
}

/// A filesystem failure: the message a user reads, and the OS's own error number.
///
/// The number exists so `FileError` is an honest `OSError`. Before this, `errno` was
/// permanently `None` and the class was an `OSError` in name only -- a caller who
/// wanted to tell "no such directory" from "disk full" had to match on message text.
///
/// `pub` for the same reason [`crate::convert::ConvertError`] is: it appears in that
/// enum's signature, and `mod errors` is private, so nothing leaves the crate.
#[derive(Debug)]
pub struct FileFailure {
    /// The user-facing message, already carrying the path.
    pub message: String,
    /// POSIX `errno`, where one could be determined. See [`posix_errno`].
    pub errno: Option<i32>,
}

impl FileFailure {
    /// Build one from an `io::Error`, prefixing `context` to its message.
    pub(crate) fn from_io(context: impl Into<String>, error: &std::io::Error) -> Self {
        Self {
            message: format!("{}: {}", context.into(), error),
            errno: posix_errno(error),
        }
    }
}

/// POSIX error numbers this crate reports. Named because the literals are
/// meaningless on sight, and identical on every platform Python runs on.
pub(crate) mod errno {
    /// Operation not permitted.
    pub(crate) const EPERM: i32 = 1;
    /// No such file or directory.
    pub(crate) const ENOENT: i32 = 2;
    /// Permission denied.
    pub(crate) const EACCES: i32 = 13;
    /// File exists.
    pub(crate) const EEXIST: i32 = 17;
    /// A path component is not a directory.
    pub(crate) const ENOTDIR: i32 = 20;
    /// Invalid argument.
    pub(crate) const EINVAL: i32 = 22;
    /// No space left on the device.
    pub(crate) const ENOSPC: i32 = 28;
}

/// Map an `io::Error` to a POSIX `errno`, or `None` when it has no useful one.
///
/// **`raw_os_error()` is only an `errno` on Unix.** On Windows it is a Win32 code
/// from an entirely different numbering -- `ERROR_PATH_NOT_FOUND` is 3, which as a
/// POSIX number means `ESRCH`, "no such process". Reporting it as `errno` would be
/// worse than reporting nothing, because it is wrong in a way that looks right.
///
/// So Unix passes the number straight through, which is exact and complete, and
/// Windows classifies through `ErrorKind` -- the portable view the standard library
/// already computes from the Win32 code. That covers fewer cases, and the ones it
/// covers are the ones a caller branches on.
fn posix_errno(error: &std::io::Error) -> Option<i32> {
    #[cfg(unix)]
    {
        if let Some(code) = error.raw_os_error() {
            return Some(code);
        }
    }
    match error.kind() {
        std::io::ErrorKind::NotFound => Some(errno::ENOENT),
        std::io::ErrorKind::PermissionDenied => Some(errno::EACCES),
        std::io::ErrorKind::NotADirectory => Some(errno::ENOTDIR),
        std::io::ErrorKind::AlreadyExists => Some(errno::EEXIST),
        std::io::ErrorKind::InvalidInput => Some(errno::EINVAL),
        std::io::ErrorKind::StorageFull => Some(errno::ENOSPC),
        _ => None,
    }
}

/// Build a `PyErr` of the class selected by `pick`.
fn raise(pick: fn(&ErrorTypes) -> &Py<PyType>, message: String) -> PyErr {
    Python::attach(|py| {
        let types = ERRORS
            .get(py)
            .expect("errors::register runs during module initialisation");
        PyErr::from_type(pick(types).bind(py).clone(), (message,))
    })
}

/// An option or argument value is invalid. Also a `ValueError`.
pub(crate) fn configuration(message: impl Into<String>) -> PyErr {
    raise(|t| &t.configuration, message.into())
}

/// An option or argument has the wrong type. Also a `TypeError`.
pub(crate) fn configuration_type(message: impl Into<String>) -> PyErr {
    raise(|t| &t.configuration_type, message.into())
}

/// The object passed as data is not a supported DataFrame. Also a `ValueError` --
/// deliberately not a `TypeError`; see the class docstring in [`register`] for why.
pub(crate) fn input_data(message: impl Into<String>) -> PyErr {
    raise(|t| &t.input_data, message.into())
}

/// A filesystem read or write failed. Also an `OSError` and a `ValueError`.
///
/// `errno` is set when the failure carried one; `strerror` and `filename` stay
/// `None` deliberately. `OSError.__str__` switches to the `[Errno n] strerror:
/// 'filename'` form as soon as `filename` is set -- discarding the message
/// entirely -- and this crate's messages say more than that form can
/// (`Failed to save workbook to 'out.xlsx': ...`, with the path already in it).
/// Setting `errno` alone leaves `str()` untouched, which is what makes this
/// additive.
///
/// `EACCES` and `EPERM` select `FilePermissionError`, the subclass that is also
/// a `PermissionError`; see [`is_permission_refusal`].
pub(crate) fn file(failure: FileFailure) -> PyErr {
    let refused = is_permission_refusal(failure.errno);
    let error = raise(
        if refused {
            |t| &t.file_permission
        } else {
            |t| &t.file
        },
        failure.message,
    );
    let Some(code) = failure.errno else {
        return error;
    };
    Python::attach(|py| {
        // Best effort: a failure to annotate must not replace the real error
        // with a reporting one. The message is already complete without it.
        let _ = error.value(py).setattr("errno", code);
    });
    error
}

/// Whether a file failure with this `errno` is a refusal of permission, which
/// [`file`] raises as `FilePermissionError`.
///
/// `EACCES` and `EPERM` are the two numbers CPython itself maps to
/// `PermissionError`, so the class agrees with what `open()` raises for the
/// same refusal.
fn is_permission_refusal(errno: Option<i32>) -> bool {
    matches!(errno, Some(errno::EACCES | errno::EPERM))
}

/// Well-formed configuration that Excel does not permit. Also a `ValueError`.
pub(crate) fn workbook_validation(message: impl Into<String>) -> PyErr {
    raise(|t| &t.workbook_validation, message.into())
}

/// Two frames on one sheet share a row. A `WorkbookValidationError`, and for
/// compatibility also a `FileError`; see the class in [`register`] for why.
pub(crate) fn frame_overlap(message: impl Into<String>) -> PyErr {
    raise(|t| &t.frame_overlap, message.into())
}

impl From<crate::convert::ConvertError> for PyErr {
    /// Routes the pipeline's one internal distinction onto the public hierarchy.
    ///
    /// This is what makes the `?` operator enough at the `lib.rs` boundary: the
    /// pipeline already decided whether a failure was the filesystem, so the boundary
    /// does not have to guess from the message text.
    fn from(error: crate::convert::ConvertError) -> Self {
        match error {
            crate::convert::ConvertError::Config(message) => configuration(message),
            crate::convert::ConvertError::File(message) => file(message),
        }
    }
}

#[cfg(test)]
mod permission_tests {
    use super::{errno, is_permission_refusal, posix_errno};

    #[test]
    fn full_storage_maps_to_enospc() {
        let error = std::io::Error::from(std::io::ErrorKind::StorageFull);
        assert_eq!(posix_errno(&error), Some(errno::ENOSPC));
    }

    #[cfg(windows)]
    #[test]
    fn native_disk_full_errors_map_to_enospc() {
        // ERROR_HANDLE_DISK_FULL and ERROR_DISK_FULL, respectively.
        for code in [39, 112] {
            let error = std::io::Error::from_raw_os_error(code);
            assert_eq!(posix_errno(&error), Some(errno::ENOSPC), "Win32 {code}");
        }
    }

    #[test]
    fn eacces_and_eperm_are_refusals() {
        // Every Python-level trigger produces EACCES, so EPERM is decided here.
        assert!(is_permission_refusal(Some(errno::EACCES)));
        assert!(is_permission_refusal(Some(errno::EPERM)));
    }

    #[test]
    fn other_failures_are_not_refusals() {
        for code in [errno::ENOENT, errno::EEXIST, errno::EINVAL] {
            assert!(!is_permission_refusal(Some(code)), "errno {code}");
        }
        assert!(!is_permission_refusal(None));
    }
}
