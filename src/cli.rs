//! Command-line entry. Flags match the Python tool, including the exit codes:
//! missing arguments exit 2, a failed split exits 1, and `--help` exits 0.

use crate::error::{Error, Result};
use crate::names::DEFAULT_NAME_TEMPLATE;
use crate::split::{list_only, load_for_split, split_book, SplitRequest};
use std::path::PathBuf;

#[derive(Clone, Debug)]
pub struct Args {
    pub input: Option<PathBuf>,
    pub sheet: Option<String>,
    pub mode: String,
    pub header_rows: Option<i64>,
    pub footer_rows: i64,
    pub key_column: Option<i64>,
    pub header_cols: Option<i64>,
    pub footer_cols: i64,
    pub key_row: Option<i64>,
    pub output_dir: Option<PathBuf>,
    pub groups: Vec<String>,
    pub name_template: Option<String>,
    pub single_workbook: bool,
    pub list_groups: bool,
}

pub fn run(argv: &[String]) -> Result<()> {
    let args = parse_args(argv)?;
    let input = args
        .input
        .clone()
        .ok_or_else(|| Error::usage("命令行运行必须提供 --input。"))?;
    let by_columns = args.mode == "row";
    let (leading, key, trailing) = if by_columns {
        (
            required(args.header_cols, "--header-cols")?,
            required(args.key_row, "--key-row")?,
            args.footer_cols,
        )
    } else {
        (
            required(args.header_rows, "--header-rows")?,
            required(args.key_column, "--key-column")?,
            args.footer_rows,
        )
    };
    if leading < 0 || trailing < 0 {
        let labels = crate::group::axis_labels(by_columns);
        return Err(Error::msg(format!(
            "{}和{}不能为负数。",
            labels.leading, labels.trailing
        )));
    }
    if key < 1 {
        let labels = crate::group::axis_labels(by_columns);
        return Err(Error::msg(format!("{}必须大于 0。", labels.key)));
    }
    let (Ok(leading), Ok(key), Ok(trailing)) = (
        u32::try_from(leading),
        u32::try_from(key),
        u32::try_from(trailing),
    ) else {
        return Err(Error::msg("固定行列数或关键行列序号超出有效范围。"));
    };
    let request = SplitRequest {
        input: input.clone(),
        sheet: args.sheet.clone(),
        by_columns,
        leading,
        key,
        trailing,
        output_dir: args.output_dir.clone(),
        groups: if args.groups.is_empty() {
            None
        } else {
            Some(args.groups.clone())
        },
        name_template: args.name_template.clone(),
        single_workbook: args.single_workbook,
    };
    let book = load_for_split(&input)?;
    if args.list_groups {
        let (title, counts) = list_only(&book, &request)?;
        println!("工作表 {title}：共 {} 个拆分对象", counts.len());
        println!("关键字\t{}数", if by_columns { "列" } else { "行" });
        for (name, count) in counts {
            println!("{name}\t{count}");
        }
        return Ok(());
    }
    let output = split_book(&book, &request, None, None)?;
    let summary = output
        .files
        .iter()
        .map(|path| path.display().to_string())
        .collect::<Vec<_>>()
        .join("\n");
    if request.single_workbook {
        println!(
            "拆分完成，共生成 1 个工作簿（{} 个工作表）：\n{summary}",
            output.sheet_titles.len()
        );
    } else {
        println!(
            "拆分完成，共生成 {} 个文件：\n{summary}",
            output.files.len()
        );
    }
    for warning in &output.warnings {
        eprintln!("公式提示：{warning}");
    }
    Ok(())
}

fn required(value: Option<i64>, flag: &str) -> Result<i64> {
    value.ok_or_else(|| Error::usage(format!("缺少参数 {flag}。")))
}

pub fn parse_args(argv: &[String]) -> Result<Args> {
    let mut args = Args {
        input: None,
        sheet: None,
        mode: "column".into(),
        header_rows: None,
        footer_rows: 0,
        key_column: None,
        header_cols: None,
        footer_cols: 0,
        key_row: None,
        output_dir: None,
        groups: Vec::new(),
        name_template: None,
        single_workbook: false,
        list_groups: false,
    };
    let mut index = 0;
    while index < argv.len() {
        let raw = &argv[index];
        let (flag, inline_value) = match raw.split_once('=') {
            Some((k, v)) if k.starts_with("--") => (k, Some(v)),
            _ => (raw.as_str(), None),
        };
        let take_value = |index: &mut usize| -> Result<String> {
            if let Some(val) = inline_value {
                *index += 1;
                return Ok(val.to_string());
            }
            let Some(next) = argv.get(*index + 1) else {
                return Err(Error::usage(format!("参数 {flag} 需要一个值。")));
            };
            *index += 2;
            Ok(next.clone())
        };
        match flag {
            "-h" | "--help" => {
                if inline_value.is_some() {
                    return Err(Error::usage(format!("无法识别的参数：{raw}")));
                }
                print_help();
                std::process::exit(0);
            }
            "--input" => {
                args.input = Some(PathBuf::from(take_value(&mut index)?));
            }
            "--sheet" => {
                args.sheet = Some(take_value(&mut index)?);
            }
            "--mode" => {
                let mode = take_value(&mut index)?;
                if mode != "column" && mode != "row" {
                    return Err(Error::usage(
                        "参数 --mode 只能是 column 或 row。".to_string(),
                    ));
                }
                args.mode = mode;
            }
            "--header-rows" => {
                let v = take_value(&mut index)?;
                args.header_rows = Some(parse_int(&v, "--header-rows")?);
            }
            "--footer-rows" => {
                let v = take_value(&mut index)?;
                args.footer_rows = parse_int(&v, "--footer-rows")?;
            }
            "--key-column" => {
                let v = take_value(&mut index)?;
                args.key_column = Some(parse_int(&v, "--key-column")?);
            }
            "--header-cols" => {
                let v = take_value(&mut index)?;
                args.header_cols = Some(parse_int(&v, "--header-cols")?);
            }
            "--footer-cols" => {
                let v = take_value(&mut index)?;
                args.footer_cols = parse_int(&v, "--footer-cols")?;
            }
            "--key-row" => {
                let v = take_value(&mut index)?;
                args.key_row = Some(parse_int(&v, "--key-row")?);
            }
            "--output-dir" => {
                args.output_dir = Some(PathBuf::from(take_value(&mut index)?));
            }
            "--group" => {
                args.groups.push(take_value(&mut index)?);
            }
            "--name-template" => {
                args.name_template = Some(take_value(&mut index)?);
            }
            "--single-workbook" => {
                if inline_value.is_some() {
                    return Err(Error::usage(format!("参数 {flag} 不接受值。")));
                }
                args.single_workbook = true;
                index += 1;
            }
            "--list-groups" => {
                if inline_value.is_some() {
                    return Err(Error::usage(format!("参数 {flag} 不接受值。")));
                }
                args.list_groups = true;
                index += 1;
            }
            other => return Err(Error::usage(format!("无法识别的参数：{other}"))),
        }
    }
    if args.name_template.is_some() && args.single_workbook {
        return Err(Error::usage(
            "--name-template 只用于每个拆分对象一个文件的输出，不能与 --single-workbook 同时使用。"
                .to_string(),
        ));
    }
    if let Some(template) = &args.name_template {
        if let Err(err) = crate::names::validate_name_template(template) {
            return Err(Error::usage(err.to_string()));
        }
    }
    Ok(args)
}

fn parse_int(text: &str, flag: &str) -> Result<i64> {
    text.parse::<i64>()
        .map_err(|_| Error::usage(format!("参数 {flag} 必须是整数。")))
}

fn print_help() {
    println!(
        "按关键列或关键行拆分 Excel，并保留原始表格样式和格式。\n\n\
用法:\n  \
excel-splitter [参数]\n\n\
不带参数时打开图形界面。命令行运行必须提供 --input，以及当前拆分方式需要的行列参数。\n\n\
参数:\n  \
--input PATH           待拆分的 Excel 文件\n  \
--sheet NAME           工作表名称，默认第一个工作表\n  \
--mode column|row      column=按关键列拆分行（默认），row=按关键行拆分列\n  \
--header-rows N        表头行数（column）\n  \
--footer-rows N        表尾行数，默认 0\n  \
--key-column N         关键列序号，从 1 开始\n  \
--header-cols N        左侧固定列数（row）\n  \
--footer-cols N        右侧固定列数，默认 0\n  \
--key-row N            关键行序号，从 1 开始\n  \
--output-dir PATH      输出目录，默认源文件旁的 split_output\n  \
--group 关键字         只输出该分组，可重复\n  \
--name-template 规则   默认 {DEFAULT_NAME_TEMPLATE}；可用 {{文件名}} {{关键字}} {{序号}} {{工作表}}\n  \
--single-workbook      合并为一个工作簿，每个分组一个工作表\n  \
--list-groups          只列出拆分对象，不生成文件\n  \
--help                 显示本说明"
    );
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn missing_input_is_a_usage_error() {
        let err = parse_args(&["--header-rows".into(), "1".into()]).unwrap();
        // Parsing itself allows a partial command; run() requires --input.
        assert!(err.input.is_none());
        let err = run(&["--header-rows".into(), "1".into()]).unwrap_err();
        assert!(err.is_usage());
        assert!(err.to_string().contains("--input"));
    }

    #[test]
    fn rejects_template_together_with_single_workbook() {
        let err = parse_args(&[
            "--input".into(),
            "x.xlsx".into(),
            "--header-rows".into(),
            "1".into(),
            "--key-column".into(),
            "1".into(),
            "--single-workbook".into(),
            "--name-template".into(),
            "{关键字}".into(),
        ])
        .unwrap_err();
        assert!(err.to_string().contains("不能与 --single-workbook"));
    }

    #[test]
    fn rejects_unknown_placeholder() {
        let err = parse_args(&[
            "--input".into(),
            "x.xlsx".into(),
            "--header-rows".into(),
            "0".into(),
            "--key-column".into(),
            "1".into(),
            "--name-template".into(),
            "{部门}".into(),
        ])
        .unwrap_err();
        assert!(err.to_string().contains("未知占位符"));
    }

    #[test]
    fn supports_equals_syntax_and_dash_values_without_hijacking_help() {
        let parsed = parse_args(&[
            "--input=report.xlsx".into(),
            "--sheet".into(),
            "--help".into(),
            "--header-rows=2".into(),
            "--footer-rows=1".into(),
            "--key-column=3".into(),
            "--group".into(),
            "-h".into(),
            "--group".into(),
            "--special".into(),
            "--group=--inline".into(),
        ])
        .unwrap();
        assert_eq!(parsed.input, Some(PathBuf::from("report.xlsx")));
        assert_eq!(parsed.sheet.as_deref(), Some("--help"));
        assert_eq!(parsed.header_rows, Some(2));
        assert_eq!(parsed.footer_rows, 1);
        assert_eq!(parsed.key_column, Some(3));
        assert_eq!(parsed.groups, vec!["-h", "--special", "--inline"]);
    }

    #[test]
    fn validates_negative_and_u32_overflow() {
        let err = run(&[
            "--input=x.xlsx".into(),
            "--header-rows=-1".into(),
            "--key-column=1".into(),
        ])
        .unwrap_err();
        assert!(err.to_string().contains("不能为负数"));
        let err = run(&[
            "--input=x.xlsx".into(),
            "--header-rows=1".into(),
            "--key-column=0".into(),
        ])
        .unwrap_err();
        assert!(err.to_string().contains("必须大于 0"));
        let err = run(&[
            "--input=x.xlsx".into(),
            "--header-rows=5000000000".into(),
            "--key-column=1".into(),
        ])
        .unwrap_err();
        assert!(err.to_string().contains("超出有效范围"));
    }
}
