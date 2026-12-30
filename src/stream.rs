//! The `streaming` option: an export whose rows go to the target while they are read.
//!
//! rust_xlsxwriter compresses each row straight into the output, so nothing is
//! staged on disk and the archive is never held in memory. Two things follow.
//!
//! - Everything `<sheetData>` comes after in the worksheet part has to be known
//!   before the first row: the writer drops a later change with a line on
//!   stderr. [`lay_out_sheet`] therefore runs before the frames, with sizes read
//!   from the frames' shapes.
//! - What has been written cannot be taken back. The whole workbook is therefore
//!   written once without its rows and to nowhere, so that an option that is
//!   refused is refused before the target has a byte.

use crate::convert::{
    add_pivot_tables, add_streaming_worksheet, apply_workbook_options, finish_sheet,
    lay_out_filters, plan_streamed_frame, reject_streaming_skips, set_compression_level,
    start_sheet, write_frame, ConvertError, FrameOutcome, PlacedFrame, SheetExtent,
    WorkbookOptions,
};
use crate::errors::{self, FileFailure};
use crate::look::WorkbookLook;
use crate::types::{pytype_name, EffectiveOpts, WriteConfig};
use crate::workbook::{save_context, save_failure, StagedFile};
use pyo3::prelude::*;
use pyo3::types::PyBytes;
use rust_xlsxwriter::{Workbook, Worksheet};
use std::fs::File;
use std::io::{self, Write};
use std::sync::{Arc, Mutex, MutexGuard, PoisonError};

/// How much of the archive is collected before it goes to the target. The
/// writer hands over single bytes of ZIP headers, and each call of an object's
/// `write()` has to wait for the GIL.
const BLOCK_BYTES: usize = 256 * 1024;

/// Hand `buffer` to a binary file-like object.
///
/// The object is written to and left open at its new position: it belongs to
/// the caller, who may be about to `seek(0)` or `getvalue()` it. A `write()`
/// that returns a count shorter than it was given -- allowed for raw,
/// unbuffered streams -- is called again with the rest. One that returns
/// `None` means would-block for RawIOBase, but acceptance for Django's
/// `HttpResponse.write` and similar response bodies. An exception raised
/// by `write()` propagates unchanged.
pub(crate) fn write_to_object(writer: &Bound<'_, PyAny>, buffer: &[u8]) -> PyResult<()> {
    let mut offset = 0;
    let mut chunk_size = buffer.len();
    while offset < buffer.len() {
        let offered = chunk_size.min(buffer.len() - offset);
        let chunk = PyBytes::new(writer.py(), &buffer[offset..offset + offered]);
        let returned = writer.call_method1("write", (chunk,))?;
        let written = if returned.is_none() {
            let raw_io = writer.py().import("io")?.getattr("RawIOBase")?;
            if writer.is_instance(&raw_io)? {
                return Err(errors::file(FileFailure {
                    message: format!(
                        "Failed to write workbook to {}: write() would block with {} bytes remaining",
                        pytype_name(writer),
                        buffer.len() - offset
                    ),
                    errno: Some(writer.py().import("errno")?.getattr("EAGAIN")?.extract()?),
                }));
            }
            offered
        } else {
            returned.extract::<usize>()?
        };
        if written == 0 {
            return Err(errors::file(FileFailure {
                message: format!(
                    "Failed to write workbook to {}: write() accepted 0 of the remaining {} bytes",
                    pytype_name(writer),
                    buffer.len() - offset
                ),
                errno: None,
            }));
        }
        let accepted = written.min(offered);
        offset += accepted;
        // Retry at the observed capacity. Grow again after a full write
        // so temporary backpressure doesn't cap every subsequent call.
        chunk_size = if accepted == offered {
            offered.saturating_mul(2)
        } else {
            accepted
        };
    }
    Ok(())
}

/// Where a streamed workbook goes.
pub(crate) enum StreamTarget<'a, 'py> {
    /// A path, replaced once the file is complete.
    Path(&'a str),
    /// The caller's object, which has every byte as soon as it is written.
    Object(&'a Bound<'py, PyAny>),
}

impl StreamTarget<'_, '_> {
    /// What a failure to write the file starts with.
    fn context(&self) -> String {
        match self {
            Self::Path(path) => save_context(path),
            Self::Object(_) => "Failed to save workbook to the output object".to_string(),
        }
    }
}

enum Sink {
    File(File),
    Object(Py<PyAny>),
}

/// What the writer's end of the stream and [`OutputStream`] share.
struct Shared {
    /// `None` once the stream is closed: later writes are taken and dropped.
    /// rust_xlsxwriter's ZIP writer completes its archive when it is dropped, and
    /// prints to stderr when that fails; after a failed export it must neither
    /// print nor send anything more to the target.
    sink: Option<Sink>,
    block: Vec<u8>,
    /// The exception the object's `write()` raised.
    raised: Option<PyErr>,
}

impl Shared {
    fn send_block(&mut self) -> io::Result<()> {
        let sent = match &mut self.sink {
            None => Ok(()),
            Some(Sink::File(file)) => file.write_all(&self.block),
            Some(Sink::Object(object)) => {
                match Python::attach(|py| write_to_object(object.bind(py), &self.block)) {
                    Ok(()) => Ok(()),
                    Err(error) => {
                        self.raised = Some(error);
                        Err(io::Error::other("the output object raised an exception"))
                    }
                }
            }
        };
        self.block.clear();
        sent
    }
}

/// The writer's end: collects blocks and sends them on.
struct BlockWriter(Arc<Mutex<Shared>>);

impl Write for BlockWriter {
    fn write(&mut self, data: &[u8]) -> io::Result<usize> {
        let mut shared = lock(&self.0);
        if shared.sink.is_some() {
            shared.block.extend_from_slice(data);
            if shared.block.len() >= BLOCK_BYTES {
                shared.send_block()?;
            }
        }
        Ok(data.len())
    }

    /// The last block is sent by [`OutputStream::finish`], not by a flush.
    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

/// Only the exporting thread takes this lock, so it is never waited for, not
/// even while an object's `write()` runs under it.
fn lock(shared: &Mutex<Shared>) -> MutexGuard<'_, Shared> {
    shared.lock().unwrap_or_else(PoisonError::into_inner)
}

/// An open streaming output. Dropping it before [`OutputStream::finish`] closes
/// it, after which the workbook can be dropped without reaching the target.
struct OutputStream {
    shared: Arc<Mutex<Shared>>,
    staged: Option<StagedFile>,
    context: String,
}

impl OutputStream {
    fn open(target: &StreamTarget<'_, '_>) -> Result<Self, FileFailure> {
        let (sink, staged) = match target {
            StreamTarget::Path(path) => {
                let staged = StagedFile::beside(path)?;
                (Sink::File(staged.second_handle()?), Some(staged))
            }
            StreamTarget::Object(object) => (Sink::Object((*object).clone().unbind()), None),
        };
        Ok(Self::to(Some(sink), staged, target.context()))
    }

    /// A stream into `sink`, or with `None` into nothing.
    fn to(sink: Option<Sink>, staged: Option<StagedFile>, context: String) -> Self {
        OutputStream {
            shared: Arc::new(Mutex::new(Shared {
                sink,
                block: Vec::new(),
                raised: None,
            })),
            staged,
            context,
        }
    }

    fn writer(&self) -> BlockWriter {
        BlockWriter(Arc::clone(&self.shared))
    }

    /// Write what follows the rows, and put a finished file in place.
    fn finish(&mut self, workbook: &mut Workbook) -> Result<(), FileFailure> {
        workbook
            .save_to_writer_finish()
            .map_err(|e| save_failure(&self.context, &e))?;
        {
            let mut shared = lock(&self.shared);
            shared
                .send_block()
                .map_err(|e| FileFailure::from_io(self.context.as_str(), &e))?;
            shared.sink = None;
        }
        match self.staged.take() {
            Some(staged) => staged.persist(),
            None => Ok(()),
        }
    }

    /// The exception of the object's `write()`, if that is what failed.
    fn raised(&self) -> Option<PyErr> {
        lock(&self.shared).raised.take()
    }
}

impl Drop for OutputStream {
    fn drop(&mut self) {
        lock(&self.shared).sink = None;
    }
}

/// CSV uses the same block writer and preserves exceptions raised by write().
pub(crate) fn stream_csv_to_object(
    py: Python<'_>,
    writer: &Bound<'_, PyAny>,
    input: &str,
    sheet: &str,
    order: crate::DateOrder,
    level: Option<u8>,
    parallel: bool,
) -> PyResult<(u32, u16)> {
    let mut output = OutputStream::open(&StreamTarget::Object(writer)).map_err(errors::file)?;
    py.detach(move || {
        let mut workbook = Workbook::new();
        let mut write = || {
            set_compression_level(&mut workbook, level);
            workbook
                .save_to_writer_start(output.writer())
                .map_err(|e| ConvertError::File(save_failure(&output.context, &e)))?;
            let counts =
                crate::convert::stream_csv_rows(&mut workbook, input, sheet, order, parallel)?;
            output.finish(&mut workbook).map_err(ConvertError::File)?;
            Ok(counts)
        };
        let result = write().map_err(|e: ConvertError| output.raised().unwrap_or_else(|| e.into()));
        // Close before the ZIP writer can finish a failed archive on drop.
        drop(output);
        result
    })
}

/// One frame of a streamed workbook.
pub(crate) struct StreamedFrame<'a, 'py> {
    /// The position of the frame's entry in the caller's list.
    pub(crate) entry: usize,
    /// The sheet name as the entry spells it, for its messages; `None` when the
    /// call has one sheet and its messages name none.
    pub(crate) label: Option<&'a str>,
    pub(crate) df: &'a Bound<'py, PyAny>,
    pub(crate) config: WriteConfig<'a>,
    pub(crate) opts: &'a EffectiveOpts<'a>,
}

impl StreamedFrame<'_, '_> {
    /// Name the frame's sheet in an error about its options or its data.
    fn named(&self, error: ConvertError) -> ConvertError {
        match (error, self.label) {
            (ConvertError::Config(message), Some(name)) => {
                ConvertError::Config(format!("sheet '{name}': {message}"))
            }
            (error, _) => error,
        }
    }
}

/// One sheet of a streamed workbook, with its frames from top to bottom. The
/// first one decides the options that describe the whole sheet.
pub(crate) struct StreamedSheet<'a, 'py> {
    pub(crate) name: &'a str,
    pub(crate) frames: Vec<StreamedFrame<'a, 'py>>,
}

/// Write a workbook row by row into `target`, sheet after sheet. Gives back
/// what each frame wrote, in the order of the caller's entries.
pub(crate) fn stream_workbook(
    py: Python<'_>,
    look: &WorkbookLook,
    sheets: &[StreamedSheet<'_, '_>],
    options: WorkbookOptions<'_>,
    target: &StreamTarget<'_, '_>,
) -> PyResult<Vec<FrameOutcome>> {
    let mut plans = Vec::with_capacity(sheets.len());
    for sheet in sheets {
        let mut planned = Vec::with_capacity(sheet.frames.len());
        for (position, frame) in sheet.frames.iter().enumerate() {
            reject_streaming_skips(&frame.config, frame.opts, position == 0)
                .map_err(ConvertError::Config)
                .and_then(|()| plan_streamed_frame(py, frame.df, &frame.config, frame.opts))
                .map(|plan| planned.push(plan))
                .map_err(|e| frame.named(e))?;
        }
        plans.push(planned);
    }
    let nowhere = OutputStream::to(None, None, target.context());
    write_workbook(
        py,
        look,
        sheets,
        &plans,
        options.for_rehearsal(),
        nowhere,
        Rows::LeaveOut,
    )?;

    let output = OutputStream::open(target).map_err(errors::file)?;
    write_workbook(py, look, sheets, &plans, options, output, Rows::Write)
}

#[derive(Clone, Copy, PartialEq)]
enum Rows {
    Write,
    LeaveOut,
}

/// Write the workbook into `output`: all of it, or for a rehearsal everything
/// but the rows. Rehearsing goes the same way as writing, so every check of the
/// options, the writer's own at save time included, has then passed.
fn write_workbook(
    py: Python<'_>,
    look: &WorkbookLook,
    sheets: &[StreamedSheet<'_, '_>],
    plans: &[Vec<FrameOutcome>],
    options: WorkbookOptions<'_>,
    mut output: OutputStream,
    rows: Rows,
) -> PyResult<Vec<FrameOutcome>> {
    let mut workbook = look.start_workbook().map_err(errors::configuration)?;
    let written = fill_workbook(py, &mut workbook, sheets, plans, options, &mut output, rows);
    // An exception of the object's `write()` reaches the writer as an I/O error.
    let written = written.map_err(|error| output.raised().unwrap_or_else(|| error.into()));
    // Closed before the workbook is dropped, which completes a broken archive.
    drop(output);
    written
}

fn fill_workbook(
    py: Python<'_>,
    workbook: &mut Workbook,
    sheets: &[StreamedSheet<'_, '_>],
    plans: &[Vec<FrameOutcome>],
    options: WorkbookOptions<'_>,
    output: &mut OutputStream,
    rows: Rows,
) -> Result<Vec<FrameOutcome>, ConvertError> {
    // The level is fixed when the archive is started.
    set_compression_level(workbook, options.compression_level);
    workbook
        .save_to_writer_start(output.writer())
        .map_err(|e| ConvertError::File(save_failure(&output.context, &e)))?;

    let active = active_sheet(sheets, &options);
    let mut written = Vec::with_capacity(sheets.len());
    for (index, (sheet, planned)) in sheets.iter().zip(plans).enumerate() {
        let lead = &sheet.frames[0];
        let worksheet =
            add_streaming_worksheet(workbook, sheet.name).map_err(|error| lead.named(error))?;
        // The writer makes a first streamed sheet the active one, and the tab
        // selection is stored before the rows.
        if active != Some(index) {
            worksheet.set_active(false);
        }
        set_used_range(worksheet, sheet, planned)
            .map_err(|e| lead.named(ConvertError::Config(e)))?;
        lay_out_sheet(py, worksheet, sheet, planned)?;
        if rows == Rows::LeaveOut {
            continue;
        }
        let mut outcomes = Vec::with_capacity(sheet.frames.len());
        for frame in &sheet.frames {
            let outcome = write_frame(
                py,
                worksheet,
                sheet.name,
                frame.df,
                &frame.config,
                frame.opts,
                &[],
                &[],
                &mut crate::apply::FormatBases::new(),
            )
            .map_err(|e| frame.named(e))?;
            outcomes.push(outcome);
        }
        written.push(outcomes);
    }

    let outcomes = match rows {
        Rows::Write => &written,
        Rows::LeaveOut => plans,
    };
    finish_options(py, workbook, sheets, outcomes, options)?;
    py.detach(|| output.finish(workbook))
        .map_err(ConvertError::File)?;

    let frames = sheets.iter().flat_map(|sheet| &sheet.frames);
    let mut outcomes: Vec<_> = frames.zip(written.into_iter().flatten()).collect();
    outcomes.sort_by_key(|(frame, _)| frame.entry);
    Ok(outcomes.into_iter().map(|(_, outcome)| outcome).collect())
}

/// Everything the worksheet part stores before its rows, and the settings after
/// them, which can be made at any time.
fn lay_out_sheet(
    py: Python<'_>,
    worksheet: &mut Worksheet,
    sheet: &StreamedSheet<'_, '_>,
    planned: &[FrameOutcome],
) -> Result<(), ConvertError> {
    let lead = &sheet.frames[0];
    let extent = SheetExtent::of(&planned.iter().collect::<Vec<_>>());
    start_sheet(worksheet, lead.opts)
        .and_then(|()| finish_sheet(worksheet, &lead.config, lead.opts, &extent))
        .map_err(|e| lead.named(ConvertError::Config(e)))?;
    for (frame, plan) in sheet.frames.iter().zip(planned) {
        lay_out_filters(py, worksheet, &frame.config, frame.opts, plan)
            .map_err(|e| frame.named(ConvertError::Config(e)))?;
    }
    Ok(())
}

/// Tell the writer the used range, which it cannot know before the rows. It
/// leaves `<dimension>` out otherwise, and openpyxl's read-only mode then has
/// no size for the sheet.
fn set_used_range(
    worksheet: &mut Worksheet,
    sheet: &StreamedSheet<'_, '_>,
    planned: &[FrameOutcome],
) -> Result<(), String> {
    let filled = || {
        let frames = sheet.frames.iter().zip(planned);
        frames.filter(|(_, plan)| plan.rows > 0 && plan.total_cols > 0)
    };
    let first_row = filled().map(|(frame, _)| frame.config.startrow).min();
    let last_row = filled()
        .map(|(frame, plan)| frame.config.startrow + plan.rows - 1)
        .max();
    let last_col = filled().map(|(_, plan)| plan.total_cols - 1).max();
    // A sheet without a cell gets "A1", as in the other modes.
    worksheet
        .set_used_range(
            first_row.unwrap_or(0),
            0,
            last_row.unwrap_or(0),
            last_col.unwrap_or(0),
        )
        .map(|_| ())
        .map_err(|e| format!("Failed to set the used range: {e}"))
}

/// The data sheet that is active when the workbook opens, or `None` when a
/// chartsheet is. `reject_sheet_state_conflicts` has made sure it is only one.
fn active_sheet(sheets: &[StreamedSheet<'_, '_>], options: &WorkbookOptions<'_>) -> Option<usize> {
    let asks = |sheet: &StreamedSheet<'_, '_>| {
        let view = sheet.frames[0].opts.sheet_view;
        view.and_then(|v| v.active) == Some(true)
    };
    sheets.iter().position(asks).or_else(|| {
        let mut chartsheets = options.chartsheets.into_iter().flatten();
        let on_chart = chartsheets.any(|(_, chart)| chart.active == Some(true) || chart.first);
        (!on_chart).then_some(0)
    })
}

/// The pivot tables and the options of the whole workbook, after every sheet.
fn finish_options(
    py: Python<'_>,
    workbook: &mut Workbook,
    sheets: &[StreamedSheet<'_, '_>],
    outcomes: &[Vec<FrameOutcome>],
    options: WorkbookOptions<'_>,
) -> Result<(), ConvertError> {
    let mut frames: Vec<_> = sheets
        .iter()
        .flat_map(|sheet| sheet.frames.iter().map(move |frame| (sheet.name, frame)))
        .zip(outcomes.iter().flatten())
        .collect();
    frames.sort_by_key(|((_, frame), _)| frame.entry);
    let placed: Vec<PlacedFrame<'_>> = frames
        .into_iter()
        .map(|((sheet, frame), outcome)| PlacedFrame {
            sheet,
            startrow: frame.config.startrow,
            header: frame.config.include_header,
            constant_memory: true,
            outcome,
            opts: frame.opts,
        })
        .collect();
    add_pivot_tables(py, workbook, &placed)?;
    apply_workbook_options(py, workbook, options)
}
