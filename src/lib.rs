//! Runs the macros of Excel workbooks without Excel.
pub mod book;
pub mod calc;
pub mod change;
pub mod excel;
pub mod files;
pub mod format;
pub mod json;
mod names;
pub mod ole;
pub mod parse;
mod regex;
pub mod run;
pub mod style;
pub mod value;
pub mod vba;
pub mod xml;
pub mod zip;
#[cfg(not(target_arch = "wasm32"))]
pub mod http;
#[cfg(not(target_arch = "wasm32"))]
pub mod mcp;
mod product;
pub use product::{Limits, Outcome, Workbook, SPEC, WorkbookInput, source_module};
#[cfg(target_arch = "wasm32")]
mod web;
