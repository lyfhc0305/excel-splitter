//! Excel 拆表工具。
//!
//! The library splits a worksheet by a key column or key row and writes `.xlsx` files that
//! keep the source styles, merged cells, formulas and print setup. The graphical interface
//! and the command line are both thin wrappers around [`split::split_book`].

pub mod cli;
pub mod convert;
pub mod dates;
pub mod error;
pub mod formula;
pub mod group;
pub mod gui;
pub mod names;
pub mod preview;
pub mod refs;
pub mod settings;
pub mod split;
pub(crate) mod ui_theme;
pub mod xlsx;
pub mod xmlutil;
