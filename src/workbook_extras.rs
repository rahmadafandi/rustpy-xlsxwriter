//! Workbook-wide options that are plain pass-through to the crate: document
//! properties, granular sheet protection and defined names.

use pyo3::prelude::*;
use pyo3::types::{
    PyAnyMethods, PyDate, PyDateTime, PyDict, PyDictMethods, PyInt, PyString, PyTimeAccess,
    PyTzInfo, PyTzInfoAccess,
};
use rust_xlsxwriter::{DocProperties, ProtectionOptions, Workbook, Worksheet};

use crate::options::{opt_at, reject_unknown_keys, value_err};

const PROPERTY_KEYS: [&str; 11] = [
    "title",
    "subject",
    "author",
    "manager",
    "company",
    "category",
    "keywords",
    "comment",
    "status",
    "hyperlink_base",
    "custom",
];

const PROTECTION_KEYS: [&str; 16] = [
    "select_locked_cells",
    "select_unlocked_cells",
    "format_cells",
    "format_columns",
    "format_rows",
    "insert_columns",
    "insert_rows",
    "insert_links",
    "delete_columns",
    "delete_rows",
    "sort",
    "use_autofilter",
    "use_pivot_tables",
    "edit_scenarios",
    "edit_objects",
    "contents",
];

type PropertySetter = fn(DocProperties, String) -> DocProperties;

/// Set the document properties shown under File > Info in Excel.
pub fn apply_properties(workbook: &mut Workbook, map: Option<&Bound<'_, PyDict>>) -> PyResult<()> {
    let Some(map) = map else { return Ok(()) };
    reject_unknown_keys(map, "properties", &PROPERTY_KEYS)?;

    let mut props = DocProperties::new();
    let setters: [(&str, PropertySetter); 10] = [
        ("title", |p, v| p.set_title(v)),
        ("subject", |p, v| p.set_subject(v)),
        ("author", |p, v| p.set_author(v)),
        ("manager", |p, v| p.set_manager(v)),
        ("company", |p, v| p.set_company(v)),
        ("category", |p, v| p.set_category(v)),
        ("keywords", |p, v| p.set_keywords(v)),
        ("comment", |p, v| p.set_comment(v)),
        ("status", |p, v| p.set_status(v)),
        ("hyperlink_base", |p, v| p.set_hyperlink_base(v)),
    ];
    for (key, set) in setters {
        if let Some(value) = opt_at::<String>(map, key, "properties")? {
            props = set(props, value);
        }
    }

    if let Some(custom) = opt_at::<Bound<'_, PyDict>>(map, "custom", "properties")? {
        for (name, value) in custom.iter() {
            let name = crate::options::key_str(&name, "properties['custom']")?;
            if name.is_empty() {
                return Err(value_err(
                    "properties: a custom property needs a name, not ''".to_string(),
                ));
            }
            props = custom_property(props, name, &value)?;
        }
    }

    workbook.set_properties(&props);
    Ok(())
}

/// One custom property, typed by its Python value.
fn custom_property(
    props: DocProperties,
    name: String,
    value: &Bound<'_, PyAny>,
) -> PyResult<DocProperties> {
    // NaT is a datetime subclass whose fields fail deep in the conversion;
    // a missing value is refused like `None`, naming the property.
    if crate::value_cascade::is_pandas_missing(value)? {
        return Err(unsupported_property(&name, value));
    }
    // bool before int: a Python bool is an int. `extract` takes numpy's
    // bool, and `__index__` numpy's integers.
    if let Ok(b) = value.extract::<bool>() {
        return Ok(props.set_custom_property(name, b));
    }
    let is_int = value.is_instance_of::<PyInt>()
        || (unsafe { pyo3::ffi::PyIndex_Check(value.as_ptr()) } != 0
            && value.call_method0("__index__").is_ok());
    if is_int {
        return match value.extract::<i32>() {
            Ok(n) => Ok(props.set_custom_property(name, n)),
            Err(_) => Err(value_err(format!(
                "properties: custom property '{name}' is {value}, past the 32-bit integer a \
                 custom property can hold. Pass it as a string or a float."
            ))),
        };
    }
    if value.is_instance_of::<PyString>() {
        return Ok(props.set_custom_property(name, value.extract::<String>()?));
    }
    // Before the dates, which are not numbers; numpy's floats included.
    if let Ok(f) = value.extract::<f64>() {
        if !f.is_finite() {
            return Err(value_err(format!(
                "properties: custom property '{name}' is {value}; a custom property must be a \
                 finite number."
            )));
        }
        return Ok(props.set_custom_property(name, f));
    }
    // datetime before date: a datetime is a date.
    let excel = if let Ok(d) = value.cast::<PyDateTime>() {
        // An aware value next to year 1 or 9999 can leave Python's range in UTC.
        match property_datetime(d) {
            Ok(d) => Some(crate::datetime::py_datetime_to_excel(&d)?),
            Err(e) if e.is_instance_of::<pyo3::exceptions::PyOverflowError>(value.py()) => {
                Some(None)
            }
            Err(e) => return Err(e),
        }
    } else if let Ok(d) = value.cast::<PyDate>() {
        Some(crate::datetime::py_date_to_excel(d)?)
    } else {
        None
    };
    match excel {
        Some(Some(when)) => Ok(props.set_custom_property(name, &when)),
        Some(None) => Err(value_err(format!(
            "properties: custom property '{name}' is {value}, outside the dates Excel can hold."
        ))),
        None => Err(unsupported_property(&name, value)),
    }
}

fn unsupported_property(name: &str, value: &Bound<'_, PyAny>) -> PyErr {
    let ty = value
        .get_type()
        .name()
        .map_or_else(|_| "?".to_string(), |n| n.to_string());
    value_err(format!(
        "properties: custom property '{name}' must be a str, int, float, bool, date or \
         datetime, not {ty}"
    ))
}

/// The datetime a custom property stores: whole seconds in UTC, which is what
/// its `vt:filetime` text says with its `Z`. An aware value is converted
/// rather than having its offset dropped, and microseconds go because the
/// crate prints a fractional value with a zeroed date.
fn property_datetime<'py>(d: &Bound<'py, PyDateTime>) -> PyResult<Bound<'py, PyDateTime>> {
    let py = d.py();
    let mut d = d.clone();
    if d.get_tzinfo().is_some() {
        d = d
            .call_method1("astimezone", (PyTzInfo::utc(py)?,))?
            .cast_into()?;
    }
    if d.get_microsecond() != 0 {
        let kwargs = PyDict::new(py);
        kwargs.set_item("microsecond", 0)?;
        d = d.call_method("replace", (), Some(&kwargs))?.cast_into()?;
    }
    Ok(d)
}

/// Parse the `protection` mapping into the crate's options.
///
/// Each key names something a user may still do on the protected sheet; keys
/// left out keep Excel's defaults.
pub fn parse_protection(map: Option<&Bound<'_, PyDict>>) -> PyResult<Option<ProtectionOptions>> {
    let Some(map) = map else { return Ok(None) };
    reject_unknown_keys(map, "protection", &PROTECTION_KEYS)?;

    let mut o = ProtectionOptions::new();
    let fields: [(&str, &mut bool); 16] = [
        ("select_locked_cells", &mut o.select_locked_cells),
        ("select_unlocked_cells", &mut o.select_unlocked_cells),
        ("format_cells", &mut o.format_cells),
        ("format_columns", &mut o.format_columns),
        ("format_rows", &mut o.format_rows),
        ("insert_columns", &mut o.insert_columns),
        ("insert_rows", &mut o.insert_rows),
        ("insert_links", &mut o.insert_links),
        ("delete_columns", &mut o.delete_columns),
        ("delete_rows", &mut o.delete_rows),
        ("sort", &mut o.sort),
        ("use_autofilter", &mut o.use_autofilter),
        ("use_pivot_tables", &mut o.use_pivot_tables),
        ("edit_scenarios", &mut o.edit_scenarios),
        ("edit_objects", &mut o.edit_objects),
        ("contents", &mut o.contents),
    ];
    for (key, field) in fields {
        if let Some(allowed) = opt_at::<bool>(map, key, "protection")? {
            *field = allowed;
        }
    }
    Ok(Some(o))
}

/// Protect a sheet with the parsed options. A password, if any, is applied
/// separately and the two combine.
pub fn apply_protection(worksheet: &mut Worksheet, options: Option<&ProtectionOptions>) {
    if let Some(options) = options {
        worksheet.protect_with_options(options);
    }
}

/// Add each `name -> formula` pair. A `Sheet!name` key is scoped to that sheet.
pub fn apply_defined_names(
    workbook: &mut Workbook,
    map: Option<&Bound<'_, PyDict>>,
) -> PyResult<()> {
    let Some(map) = map else { return Ok(()) };
    let sheets: Vec<String> = workbook.worksheets().iter().map(|w| w.name()).collect();
    // Excel matches names, and sheet names, ignoring case.
    let mut seen: std::collections::HashMap<(Option<String>, String), String> =
        std::collections::HashMap::new();
    for (name, formula) in map.iter() {
        let name = crate::options::key_str(&name, "defined_names")?;
        let formula: String = crate::options::extract_as(&formula, &name, "defined_names")?;
        let what = format!("defined_names['{name}']");
        crate::formula::check_formula(&formula, &what)?;
        crate::formula::check_no_placeholders(&formula, &what)?;
        // A defined name cannot hold '!', so the last one ends the scope.
        let (scope, bare) = match name.rsplit_once('!') {
            Some((scope, bare)) => {
                let sheet = match scope.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
                    Some(quoted) => quoted.replace("''", "'"),
                    None => scope.to_string(),
                };
                if !sheets.contains(&sheet) {
                    return Err(value_err(format!(
                        "{what}: the scope names sheet '{sheet}', which the workbook does not have"
                    )));
                }
                (Some(sheet.to_lowercase()), bare)
            }
            None => (None, name.as_str()),
        };
        if let Some(first) = seen.insert((scope, bare.to_lowercase()), name.clone()) {
            return Err(value_err(format!(
                "{what}: '{first}' already defines this name in the same scope; Excel \
                 matches names ignoring case"
            )));
        }
        workbook
            .define_name(name, &formula)
            .map_err(|e| value_err(format!("defined_names: {e}")))?;
    }
    Ok(())
}

/// Embed a `vbaProject.bin`, extracted from an existing `.xlsm`, so the
/// workbook carries its macros. Excel refuses to open macros in a file named
/// anything but `.xlsm`, so a path target is checked here rather than leaving
/// a file Excel will not open.
pub fn apply_vba_project(
    py: Python,
    workbook: &mut Workbook,
    project: Option<std::path::PathBuf>,
    target: &Py<PyAny>,
) -> PyResult<()> {
    let Some(project) = project else {
        return Ok(());
    };
    if let Ok(path) = target.extract::<std::path::PathBuf>(py) {
        let xlsm = path
            .extension()
            .is_some_and(|e| e.eq_ignore_ascii_case("xlsm"));
        if !xlsm {
            return Err(value_err(format!(
                "vba_project: a workbook with macros must be saved as .xlsm, not '{}'",
                path.display()
            )));
        }
    }
    // Only a failed read can go wrong here.
    workbook.add_vba_project(&project).map_err(|e| {
        let msg = format!("vba_project '{}': {e}", project.display());
        match e {
            rust_xlsxwriter::XlsxError::IoError(io) => crate::atomic_file::os_err(&io, msg),
            _ => PyErr::new::<pyo3::exceptions::PyIOError, _>(msg),
        }
    })?;
    Ok(())
}
