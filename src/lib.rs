//! Runs the macros of Excel workbooks without Excel.
pub mod book;
pub mod calc;
pub mod change;
pub mod excel;
pub mod files;
pub mod format;
#[cfg(not(target_arch = "wasm32"))]
pub mod http;
pub mod json;
#[cfg(not(target_arch = "wasm32"))]
pub mod mcp;
mod more;
mod names;
pub mod ole;
pub mod parse;
mod prefix;
mod product;
mod regex;
mod risk;
pub mod run;
pub mod style;
pub mod value;
pub mod vba;
pub mod xml;
pub mod zip;
pub use product::{Limits, Outcome, SPEC, Workbook, WorkbookInput, source_module};
#[cfg(target_arch = "wasm32")]
mod web;
