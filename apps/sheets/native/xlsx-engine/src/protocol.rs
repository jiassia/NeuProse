

use std::collections::VecDeque;
use std::io::{self, BufWriter, Write};
use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex};
use std::thread;

use crate::archive::{
    EntryContent, StreamPatchEntry, archive_manifest, read_entries_to_dir, save_archive,
    scan_entries_for_text,
};
use crate::find::FindCellsRequest;
use crate::recalc::{RecalcCache, RecalcEdit, RecalcRead, recalc_cells_reporting};
use crate::{CellRange, SidecarError, THREADS, WorkbookSessions};
use serde::{Deserialize, Serialize};
use serde_json::Value;

pub const PROTOCOL_VERSION: u8 = 1;

fn default_locale() -> String {
    "zh".to_owned()
}

#[derive(Debug, Deserialize)]
#[serde(tag = "command", rename_all = "snake_case")]
pub enum Command {
    Open {
        path: PathBuf,
        #[serde(default = "default_locale")]
        locale: String,
        #[serde(default, rename = "shortDateFormat")]
        short_date_format: Option<String>,
    },
    ReadRange {
        #[serde(rename = "sessionId")]
        session_id: String,
        #[serde(rename = "sheetId")]
        sheet_id: String,
        range: CellRange,
    },
    Close {
        #[serde(rename = "sessionId")]
        session_id: String,
    },
    ReadMedia {
        #[serde(rename = "sessionId")]
        session_id: String,
        #[serde(rename = "visualId")]
        visual_id: String,
    },
    ReadFormulaCells {
        #[serde(rename = "sessionId")]
        session_id: String,
        #[serde(rename = "sheetId")]
        sheet_id: String,
    },
    FindCells(FindCellsRequest),
    ReadRowOutline {
        #[serde(rename = "sessionId")]
        session_id: String,
        #[serde(rename = "sheetId")]
        sheet_id: String,
    },
    Cancel {
        #[serde(rename = "targetRequestId")]
        target_request_id: String,
    },
    #[serde(rename_all = "camelCase")]
    ArchiveManifest {
        path: PathBuf,
    },
    #[serde(rename_all = "camelCase")]
    ReadEntries {
        path: PathBuf,
        entries: Vec<String>,
        output_dir: PathBuf,
    },
    #[serde(rename_all = "camelCase")]
    ScanEntries {
        path: PathBuf,
        entries: Vec<String>,
        needle: String,
    },
    #[serde(rename_all = "camelCase")]
    ConvertWorkbook {
        path: PathBuf,
        target_path: PathBuf,
    },
    #[serde(rename_all = "camelCase")]
    SaveArchive {
        source_path: PathBuf,
        target_path: PathBuf,
        replacements: Vec<EntryContent>,
        removals: Vec<String>,
        additions: Vec<EntryContent>,

        #[serde(default)]
        stream_patches: Vec<StreamPatchEntry>,
    },
    #[serde(rename_all = "camelCase")]
    RecalcCells {
        path: PathBuf,
        #[serde(default)]
        edits: Vec<RecalcEdit>,
        #[serde(default)]
        reads: Vec<RecalcRead>,

#[serde(default)]
        report_stale: bool,
    },
    #[serde(rename_all = "camelCase")]
    UpdateExternalLinks {
        path: PathBuf,
    },
    #[serde(rename_all = "camelCase")]
    ReadExternalLinks {
        path: PathBuf,
    },
    #[serde(rename_all = "camelCase")]
    ListExternalLinks {
        path: PathBuf,
    },
    #[serde(rename_all = "camelCase")]
    ReadExternalLinkUsage {
        path: PathBuf,
    },
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Request {
    pub version: u8,
    pub request_id: String,
    #[serde(flatten)]
    pub command: Command,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Response {
    version: u8,
    request_id: String,
    ok: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    result: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    error: Option<ErrorBody>,
}

#[derive(Serialize)]
pub struct ErrorBody {
    code: &'static str,
    message: String,
}

pub type SharedOutput = Arc<Mutex<BufWriter<io::Stdout>>>;

pub fn write_response(output: &SharedOutput, response: &Response) -> Result<(), ()> {
    let mut output = output
        .lock()
        .unwrap_or_else(|poisoned| poisoned.into_inner());
    if serde_json::to_writer(&mut *output, response).is_err()
        || output.write_all(b"\n").is_err()
        || output.flush().is_err()
    {
        return Err(());
    }
    Ok(())
}

pub struct RecalcWorker {
    cache: Arc<Mutex<RecalcCache>>,

pending_purges: Arc<Mutex<Vec<PathBuf>>>,
    busy: Arc<AtomicBool>,
}

struct BusyReset(Arc<AtomicBool>);

impl Drop for BusyReset {
    fn drop(&mut self) {
        self.0.store(false, Ordering::Release);
    }
}

impl Default for RecalcWorker {
    fn default() -> Self {
        Self::new()
    }
}

impl RecalcWorker {
    pub fn new() -> Self {
        Self {
            cache: Arc::new(Mutex::new(RecalcCache::new())),
            pending_purges: Arc::new(Mutex::new(Vec::new())),
            busy: Arc::new(AtomicBool::new(false)),
        }
    }

    fn queue_purge(&self, path: &PathBuf) {
        self.pending_purges
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .push(path.clone());
    }

fn purge_now_or_queue(&self, path: &PathBuf) {
        match self.cache.try_lock() {
            Ok(mut cache) => cache.purge(path),
            Err(std::sync::TryLockError::Poisoned(poisoned)) => poisoned.into_inner().purge(path),
            Err(std::sync::TryLockError::WouldBlock) => self.queue_purge(path),
        }
    }

    fn drain_purges(&self, cache: &mut RecalcCache) {
        let purges: Vec<PathBuf> = self
            .pending_purges
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner())
            .drain(..)
            .collect();
        for purge in &purges {
            cache.purge(purge);
        }
    }

fn run(
        &self,
        request_id: String,
        path: &PathBuf,
        edits: &[RecalcEdit],
        reads: &[RecalcRead],
        report_stale: bool,
    ) -> Response {
        let mut cache = self
            .cache
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        self.drain_purges(&mut cache);
        let response = match recalc_cells_reporting(&mut cache, path, edits, reads, report_stale)
            .and_then(to_json_value)
        {
            Ok(value) => Response::success(request_id, value),
            Err(error) => Response::from_error(request_id, error),
        };

self.drain_purges(&mut cache);
        response
    }

fn dispatch(
        &self,
        request_id: String,
        path: PathBuf,
        edits: Vec<RecalcEdit>,
        reads: Vec<RecalcRead>,
        report_stale: bool,
        output: &SharedOutput,
    ) -> Option<Response> {
        if !THREADS {
            return Some(self.run(request_id, &path, &edits, &reads, report_stale));
        }
        if self
            .busy
            .compare_exchange(false, true, Ordering::AcqRel, Ordering::Acquire)
            .is_err()
        {
            return Some(Response::failure(
                request_id,
                "recalc_busy",
                "Formula engine is busy with another recalculation.".into(),
            ));
        }
        let worker = Self {
            cache: Arc::clone(&self.cache),
            pending_purges: Arc::clone(&self.pending_purges),
            busy: Arc::clone(&self.busy),
        };
        let output = Arc::clone(output);
        let reply_id = request_id.clone();
        let spawned = thread::Builder::new()
            .name("xlsx-recalc".into())
            .spawn(move || {
                let reset = BusyReset(Arc::clone(&worker.busy));
                let response = worker.run(request_id, &path, &edits, &reads, report_stale);

drop(reset);
                let _ = write_response(&output, &response);
            });
        match spawned {
            Ok(_) => None,
            Err(error) => {
                self.busy.store(false, Ordering::Release);
                Some(Response::failure(
                    reply_id,
                    "io_error",
                    format!("Unable to start the recalc worker: {error}"),
                ))
            }
        }
    }
}

#[derive(Clone)]
pub struct CancelledRequests(Arc<Mutex<VecDeque<String>>>);

const MAX_CANCELLED_REQUESTS: usize = 256;

impl Default for CancelledRequests {
    fn default() -> Self {
        Self::new()
    }
}

impl CancelledRequests {
    pub fn new() -> Self {
        Self(Arc::new(Mutex::new(VecDeque::new())))
    }

    pub fn insert(&self, request_id: String) {
        let mut ids = self
            .0
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        if ids.len() >= MAX_CANCELLED_REQUESTS {
            ids.pop_front();
        }
        ids.push_back(request_id);
    }

    fn take(&self, request_id: &str) -> bool {
        let mut ids = self
            .0
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        match ids.iter().position(|id| id == request_id) {
            Some(index) => {
                ids.remove(index);
                true
            }
            None => false,
        }
    }
}

#[derive(Clone)]
pub struct InFlightRequest(Arc<InFlightState>);

struct InFlightState {
    id: Mutex<String>,
    cancelled: Arc<AtomicBool>,
}

impl Default for InFlightRequest {
    fn default() -> Self {
        Self::new()
    }
}

impl InFlightRequest {
    pub fn new() -> Self {
        Self(Arc::new(InFlightState {
            id: Mutex::new(String::new()),
            cancelled: Arc::new(AtomicBool::new(false)),
        }))
    }

pub fn begin(&self, request_id: &str) {
        *self
            .0
            .id
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner()) = request_id.to_owned();
        self.0.cancelled.store(false, Ordering::Release);
    }

pub fn cancel(&self, target_request_id: &str) {
        let id = self
            .0
            .id
            .lock()
            .unwrap_or_else(|poisoned| poisoned.into_inner());
        if *id == target_request_id {
            self.0.cancelled.store(true, Ordering::Release);
        }
    }

fn flag(&self) -> Arc<AtomicBool> {
        Arc::clone(&self.0.cancelled)
    }
}

pub struct Engine {
    sessions: WorkbookSessions,
    recalc: RecalcWorker,
    cancelled: CancelledRequests,
    in_flight: InFlightRequest,
    output: SharedOutput,
}

impl Engine {
    pub fn new() -> Self {
        Self {
            sessions: WorkbookSessions::new(),
            recalc: RecalcWorker::new(),
            cancelled: CancelledRequests::new(),
            in_flight: InFlightRequest::new(),
            output: Arc::new(Mutex::new(BufWriter::new(io::stdout()))),
        }
    }

pub fn handle_line(&mut self, line: &str) -> Option<String> {
        let response = match serde_json::from_str::<Request>(line) {
            Ok(request) => {
                self.in_flight.begin(&request.request_id);
                handle_request(
                    request,
                    &mut self.sessions,
                    &self.recalc,
                    &self.cancelled,
                    &self.in_flight,
                    &self.output,
                )?
            }
            Err(error) => Response::failure(
                String::new(),
                "invalid_json",
                format!("Invalid sidecar request: {error}"),
            ),
        };
        Some(serde_json::to_string(&response).unwrap_or_default())
    }
}

impl Default for Engine {
    fn default() -> Self {
        Self::new()
    }
}

#[cfg(test)]
fn handle_line(
    line: &str,
    sessions: &mut WorkbookSessions,
    recalc: &RecalcWorker,
    cancelled: &CancelledRequests,
    in_flight: &InFlightRequest,
    output: &SharedOutput,
) -> Option<Response> {
    let request: Request = match serde_json::from_str(line) {
        Ok(request) => request,
        Err(error) => {
            return Some(Response::failure(
                String::new(),
                "invalid_json",
                format!("Invalid sidecar request: {error}"),
            ));
        }
    };
    handle_request(request, sessions, recalc, cancelled, in_flight, output)
}

pub fn handle_request(
    request: Request,
    sessions: &mut WorkbookSessions,
    recalc: &RecalcWorker,
    cancelled: &CancelledRequests,
    in_flight: &InFlightRequest,
    output: &SharedOutput,
) -> Option<Response> {
    if cancelled.take(&request.request_id) {
        return Some(Response::failure(
            request.request_id,
            "cancelled",
            "Request was cancelled by the client.".into(),
        ));
    }
    if request.version != PROTOCOL_VERSION {
        return Some(Response::failure(
            request.request_id,
            "unsupported_version",
            "Unsupported sidecar protocol version.".into(),
        ));
    }

    let request_id = request.request_id;
    let result = match request.command {
        Command::Open {
            path,
            locale,
            short_date_format,
        } => {

let in_flight_cancelled = in_flight.flag();
            sessions
                .open_with_locale(&path, &locale, short_date_format.as_deref(), &in_flight_cancelled)
                .and_then(to_json_value)
        }
        Command::ReadRange {
            session_id,
            sheet_id,
            range,
        } => sessions
            .read_range(&session_id, &sheet_id, &range)
            .and_then(to_json_value),
        Command::Close { session_id } => {

if let Some(path) = sessions.session_path(&session_id) {
                recalc.purge_now_or_queue(&path);
            }
            sessions
                .close(&session_id)
                .and_then(|()| to_json_value(serde_json::json!({ "closed": true })))
        }
        Command::ReadMedia {
            session_id,
            visual_id,
        } => sessions
            .read_media(&session_id, &visual_id)
            .and_then(to_json_value),
        Command::ReadFormulaCells {
            session_id,
            sheet_id,
        } => sessions
            .read_formula_cells(&session_id, &sheet_id)
            .and_then(to_json_value),
        Command::FindCells(request) => sessions
            .find_cells(&request, &in_flight.flag())
            .and_then(to_json_value),
        Command::ReadRowOutline {
            session_id,
            sheet_id,
        } => sessions
            .read_row_outline(&session_id, &sheet_id)
            .and_then(to_json_value),

Command::Cancel { target_request_id } => {
            cancelled.insert(target_request_id);
            to_json_value(serde_json::json!({ "cancelled": true }))
        }
        Command::ConvertWorkbook { path, target_path } => {
            crate::convert::convert_to_xlsx(&path, &target_path).and_then(|result| {
                to_json_value(serde_json::json!({
                    "sheets": result.sheets,
                    "cells": result.cells,
                }))
            })
        }
        Command::ArchiveManifest { path } => archive_manifest(&path)
            .and_then(|entries| to_json_value(serde_json::json!({ "entries": entries }))),
        Command::ReadEntries {
            path,
            entries,
            output_dir,
        } => read_entries_to_dir(&path, &entries, &output_dir)
            .and_then(|extracted| to_json_value(serde_json::json!({ "entries": extracted }))),
        Command::ScanEntries {
            path,
            entries,
            needle,
        } => scan_entries_for_text(&path, &entries, &needle)
            .and_then(|matches| to_json_value(serde_json::json!({ "matches": matches }))),
        Command::SaveArchive {
            source_path,
            target_path,
            replacements,
            removals,
            additions,
            stream_patches,
        } => {

recalc.queue_purge(&target_path);
            save_archive(
                &source_path,
                &target_path,
                &replacements,
                &removals,
                &additions,
                &stream_patches,
            )
            .and_then(to_json_value)
        }
        Command::RecalcCells {
            path,
            edits,
            reads,
            report_stale,
        } => {
            return recalc.dispatch(request_id, path, edits, reads, report_stale, output);
        }
        Command::UpdateExternalLinks { path } => {
            crate::external_links::update_external_link_values(&path).and_then(to_json_value)
        }
        Command::ReadExternalLinks { path } => {
            crate::external_links::read_external_link_statuses(&path).and_then(to_json_value)
        }
        Command::ListExternalLinks { path } => {
            crate::external_links::list_external_link_statuses(&path).and_then(to_json_value)
        }
        Command::ReadExternalLinkUsage { path } => {
            crate::external_links::read_external_link_usage(&path)
                .and_then(|links| to_json_value(serde_json::json!({ "links": links })))
        }
    };
    Some(match result {
        Ok(value) => Response::success(request_id, value),
        Err(error) => Response::from_error(request_id, error),
    })
}

fn to_json_value<T: Serialize>(value: T) -> Result<Value, SidecarError> {
    serde_json::to_value(value).map_err(SidecarError::from)
}

impl Response {
    pub fn success(request_id: String, result: Value) -> Self {
        Self {
            version: PROTOCOL_VERSION,
            request_id,
            ok: true,
            result: Some(result),
            error: None,
        }
    }

    pub fn from_error(request_id: String, error: SidecarError) -> Self {
        let code = match error {
            SidecarError::InvalidRequest(_) => "invalid_request",
            SidecarError::Io(_) => "io_error",
            SidecarError::Workbook(_) => "workbook_error",
            SidecarError::Cancelled => "cancelled",
        };
        Self::failure(request_id, code, error.to_string())
    }

    pub fn failure(request_id: String, code: &'static str, message: String) -> Self {
        Self {
            version: PROTOCOL_VERSION,
            request_id,
            ok: false,
            result: None,
            error: Some(ErrorBody { code, message }),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use ironcalc::base::Model;
    use ironcalc::export::save_to_xlsx;
    use std::path::Path;

    fn write_workbook(path: &Path) {
        let mut model = Model::new_empty("fixture", "en", "UTC", "en").unwrap();
        model.set_user_input(0, 1, 1, "10".to_string()).unwrap();
        model.set_user_input(0, 2, 1, "=A1*2".to_string()).unwrap();
        model.evaluate();
        save_to_xlsx(&model, path.to_str().unwrap()).unwrap();
    }

    fn expect_ok(response: Response) -> Value {
        assert!(
            response.ok,
            "{:?}",
            response.error.map(|error| error.message)
        );
        response.result.unwrap()
    }

    fn recalc_reads() -> Vec<RecalcRead> {
        serde_json::from_value(serde_json::json!([{
            "sheet": "Sheet1",
            "range": { "startRow": 0, "endRow": 1, "startColumn": 0, "endColumn": 0 },
        }]))
        .unwrap()
    }

#[test]
    fn save_archive_keeps_the_source_resident_model_warm() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        let target = dir.path().join("recovery.xlsx");
        write_workbook(&source);
        let mut sessions = WorkbookSessions::new();
        let recalc = RecalcWorker::new();
        let in_flight = InFlightRequest::new();
        let output: SharedOutput = Arc::new(Mutex::new(BufWriter::new(io::stdout())));

        let first = expect_ok(recalc.run("r".into(), &source, &[], &recalc_reads(), false));
        assert_eq!(first["cached"], serde_json::json!(false));

        let save = serde_json::json!({
            "version": 1,
            "requestId": "s",
            "command": "save_archive",
            "sourcePath": source,
            "targetPath": target,
            "replacements": [],
            "removals": [],
            "additions": [],
        });
        expect_ok(
            handle_line(
                &save.to_string(),
                &mut sessions,
                &recalc,
                &CancelledRequests::new(),
                &in_flight,
                &output,
            )
            .unwrap(),
        );

        let second = expect_ok(recalc.run("r2".into(), &source, &[], &recalc_reads(), false));
        assert_eq!(second["cached"], serde_json::json!(true));
    }

#[test]
    fn external_link_usage_response_wraps_the_links() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("book.xlsx");
        crate::external_links::tests::write_dependent_fixture(&path, "gone.xlsx");
        let mut sessions = WorkbookSessions::new();
        let recalc = RecalcWorker::new();
        let in_flight = InFlightRequest::new();
        let output: SharedOutput = Arc::new(Mutex::new(BufWriter::new(io::stdout())));
        let request = serde_json::json!({
            "version": 1,
            "requestId": "u",
            "command": "read_external_link_usage",
            "path": path,
        });
        let result = expect_ok(
            handle_line(
                &request.to_string(),
                &mut sessions,
                &recalc,
                &CancelledRequests::new(),
                &in_flight,
                &output,
            )
            .unwrap(),
        );
        let links = result["links"].as_array().unwrap();
        assert_eq!(links[0]["index"], serde_json::json!(1));
        assert_eq!(links[0]["cells"][0]["sheet"], serde_json::json!("Sheet1"));
    }

#[test]
    fn cancelled_requests_are_skipped_once() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        write_workbook(&source);
        let mut sessions = WorkbookSessions::new();
        let recalc = RecalcWorker::new();
        let cancelled = CancelledRequests::new();
        let in_flight = InFlightRequest::new();
        let output: SharedOutput = Arc::new(Mutex::new(BufWriter::new(io::stdout())));
        let cancel = serde_json::json!({
            "version": 1,
            "requestId": "c",
            "command": "cancel",
            "targetRequestId": "victim",
        });
        expect_ok(
            handle_line(
                &cancel.to_string(),
                &mut sessions,
                &recalc,
                &cancelled,
                &in_flight,
                &output,
            )
            .unwrap(),
        );

        let open = serde_json::json!({
            "version": 1,
            "requestId": "victim",
            "command": "open",
            "path": source,
        });
        let skipped = handle_line(
            &open.to_string(),
            &mut sessions,
            &recalc,
            &cancelled,
            &in_flight,
            &output,
        )
        .unwrap();
        assert!(!skipped.ok);
        assert_eq!(skipped.error.unwrap().code, "cancelled");

        expect_ok(
            handle_line(
                &open.to_string(),
                &mut sessions,
                &recalc,
                &cancelled,
                &in_flight,
                &output,
            )
            .unwrap(),
        );
    }

#[test]
    fn cancel_during_an_in_flight_open_abandons_it() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        write_workbook(&source);
        let mut sessions = WorkbookSessions::new();
        let recalc = RecalcWorker::new();
        let cancelled = CancelledRequests::new();
        let in_flight = InFlightRequest::new();
        let output: SharedOutput = Arc::new(Mutex::new(BufWriter::new(io::stdout())));

in_flight.begin("victim");
        in_flight.cancel("victim");

assert!(!cancelled.take("victim"));

        let open = serde_json::json!({
            "version": 1,
            "requestId": "victim",
            "command": "open",
            "path": source,
        });
        let response = handle_line(
            &open.to_string(),
            &mut sessions,
            &recalc,
            &cancelled,
            &in_flight,
            &output,
        )
        .unwrap();
        assert!(
            !response.ok,
            "the in-flight open ran after its cancel landed"
        );
        assert_eq!(response.error.unwrap().code, "cancelled");

assert!(response.result.is_none());

in_flight.begin("other");
        in_flight.cancel("other");
        in_flight.begin("later");
        in_flight.cancel("other");
        let queued = handle_line(
            &serde_json::json!({
                "version": 1,
                "requestId": "queued",
                "command": "open",
                "path": source,
            })
            .to_string(),
            &mut sessions,
            &recalc,
            &cancelled,
            &in_flight,
            &output,
        )
        .unwrap();
        assert!(
            queued.ok,
            "a cancel for an id that already replied must not skip it"
        );
    }

#[test]
    fn queued_purge_applies_before_the_next_recalc() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        write_workbook(&source);
        let recalc = RecalcWorker::new();

        expect_ok(recalc.run("r".into(), &source, &[], &recalc_reads(), false));
        recalc.queue_purge(&source);
        let second = expect_ok(recalc.run("r2".into(), &source, &[], &recalc_reads(), false));
        assert_eq!(second["cached"], serde_json::json!(false));
    }

#[test]
    fn close_purge_applies_immediately_when_cache_is_free() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        write_workbook(&source);
        let recalc = RecalcWorker::new();

        expect_ok(recalc.run("r".into(), &source, &[], &recalc_reads(), false));
        recalc.purge_now_or_queue(&source);
        assert!(recalc.pending_purges.lock().unwrap().is_empty());
        let second = expect_ok(recalc.run("r2".into(), &source, &[], &recalc_reads(), false));
        assert_eq!(second["cached"], serde_json::json!(false));
    }

#[test]
    fn close_purge_queues_while_cache_is_locked() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        write_workbook(&source);
        let recalc = RecalcWorker::new();

        let guard = recalc.cache.lock().unwrap();
        recalc.purge_now_or_queue(&source);
        drop(guard);
        assert_eq!(recalc.pending_purges.lock().unwrap().len(), 1);
    }

#[test]
    fn concurrent_recalc_reports_busy() {

        if !THREADS {
            return;
        }
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("open.xlsx");
        write_workbook(&source);
        let recalc = RecalcWorker::new();
        let output: SharedOutput = Arc::new(Mutex::new(BufWriter::new(io::stdout())));

        recalc.busy.store(true, Ordering::Release);
        let response = recalc
            .dispatch(
                "r".into(),
                source,
                Vec::new(),
                recalc_reads(),
                false,
                &output,
            )
            .unwrap();
        assert!(!response.ok);
        assert_eq!(response.error.unwrap().code, "recalc_busy");
    }
}
