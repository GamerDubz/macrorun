use crate::json::Json;
use crate::{Limits, Workbook, WorkbookInput};
use std::cell::RefCell;

thread_local! {
    static INPUT: RefCell<[Vec<u8>; 2]> = const { RefCell::new([Vec::new(), Vec::new()]) };
    static OUTPUT: RefCell<[Vec<u8>; 2]> = const { RefCell::new([Vec::new(), Vec::new()]) };
}

#[unsafe(no_mangle)]
pub extern "C" fn room(index: usize, size: usize) -> *mut u8 {
    INPUT.with_borrow_mut(|inputs| {
        let slot = index % inputs.len();
        let input = &mut inputs[slot];
        input.resize(size, 0);
        input.as_mut_ptr()
    })
}

#[unsafe(no_mangle)]
pub extern "C" fn process(clock: f64) {
    crate::format::CLOCK.set(clock);
    let [bytes, request] = INPUT.take();
    let result = request_result(&bytes, &request).unwrap_or_else(|message| {
        (
            Json::Map(vec![("error".into(), Json::Str(message))]),
            Vec::new(),
        )
    });
    OUTPUT.set([result.0.to_string().into_bytes(), result.1]);
}

fn request_result(bytes: &[u8], request: &[u8]) -> Result<(Json, Vec<u8>), String> {
    let params = std::str::from_utf8(request)
        .ok()
        .and_then(Json::parse)
        .ok_or("Invalid worker request.")?;
    let name = params
        .get("name")
        .str()
        .ok_or("Provide an input filename.")?;
    let workbook = Workbook::open(WorkbookInput { name, bytes })?;
    let Some(procedure) = params.get("macro").str() else {
        return Ok((workbook.inspect()?, Vec::new()));
    };
    let limits = Limits {
        answers: params
            .get("answers")
            .list()
            .iter()
            .filter_map(Json::str)
            .map(String::from)
            .collect(),
        ..Limits::default()
    };
    let args = params
        .get("arguments")
        .list()
        .iter()
        .filter_map(Json::str)
        .map(String::from)
        .collect::<Vec<_>>();
    let details = params.get("details").num().map(|n| n as usize);
    let result = workbook.rehearse(procedure, &args, limits, false, details)?;
    Ok((result.json(), result.bytes))
}

#[unsafe(no_mangle)]
pub extern "C" fn out(index: usize) -> *const u8 {
    OUTPUT.with_borrow(|output| output[index % output.len()].as_ptr())
}

#[unsafe(no_mangle)]
pub extern "C" fn len(index: usize) -> usize {
    OUTPUT.with_borrow(|output| output[index % output.len()].len())
}
