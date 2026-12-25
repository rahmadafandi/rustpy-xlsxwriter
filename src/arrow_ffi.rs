//! Arrow C Stream Interface bridge — converts Python objects with
//! `__arrow_c_stream__` into Rust `arrow_array::RecordBatchReader`
//! without the `pyo3-arrow` crate (avoids chrono-tz compile issues).

use arrow_array::ffi_stream::{FFI_ArrowArrayStream, RecordBatchStreamReader};
use arrow_array::RecordBatchReader;
use arrow_schema::ArrowError;
use pyo3::prelude::*;
use pyo3::Py;

/// Error for a failed Arrow `RecordBatch` read, shared by the Excel and CSV
/// Arrow paths.
pub fn batch_read_err(e: impl std::fmt::Display) -> PyErr {
    PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!("Failed to read Arrow batch: {}", e))
}

/// Call `obj.__arrow_c_stream__()` and consume the returned PyCapsule
/// to produce a `Box<dyn RecordBatchReader + Send>`.
pub fn stream_to_reader(
    obj: &Py<PyAny>,
    py: Python<'_>,
) -> PyResult<Box<dyn RecordBatchReader + Send>> {
    // A polars Null column exports a buffer arrow-rs refuses; see `arrow_ready`.
    static READY: pyo3::sync::PyOnceLock<Py<PyAny>> = pyo3::sync::PyOnceLock::new();
    let ready = READY.get_or_try_init(py, || -> PyResult<Py<PyAny>> {
        Ok(py
            .import("rustpy_xlsxwriter._timezones")?
            .getattr("arrow_ready")?
            .unbind())
    })?;
    let obj = ready.call1(py, (obj,))?;

    // 1. Call __arrow_c_stream__(None) → PyCapsule
    let capsule = obj.call_method1(py, "__arrow_c_stream__", (py.None(),))?;
    let capsule_bound = capsule.bind(py);

    // 2. Extract the raw pointer from the PyCapsule
    let ptr = unsafe {
        let cap_ptr =
            pyo3::ffi::PyCapsule_GetPointer(capsule_bound.as_ptr(), c"arrow_array_stream".as_ptr());
        if cap_ptr.is_null() {
            // Taking the pending error clears it; one left set makes the next
            // Python call fail with a SystemError.
            let err = PyErr::new::<pyo3::exceptions::PyValueError, _>(
                "__arrow_c_stream__() did not return an 'arrow_array_stream' PyCapsule",
            );
            err.set_cause(py, Some(PyErr::fetch(py)));
            return Err(err);
        }
        cap_ptr as *mut FFI_ArrowArrayStream
    };

    // 3. Convert FFI stream to Rust RecordBatchReader
    let stream = unsafe { RecordBatchStreamReader::from_raw(ptr) }.map_err(|e: ArrowError| {
        PyErr::new::<pyo3::exceptions::PyRuntimeError, _>(format!(
            "Failed to create Arrow reader from stream: {}",
            e
        ))
    })?;

    Ok(Box::new(stream))
}
