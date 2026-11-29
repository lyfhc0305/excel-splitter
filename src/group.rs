//! Which rows or columns each keyword keeps, and which of those groups the user asked for.

use crate::error::{Error, Result};
use std::collections::{HashMap, HashSet};

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Groups {
    /// Keyword, then the source indexes that belong to it, in sheet order.
    pub items: Vec<(String, Vec<u32>)>,
    pub blank: Option<String>,
}

impl Groups {
    pub fn names(&self) -> Vec<String> {
        self.items.iter().map(|(name, _)| name.clone()).collect()
    }

    pub fn is_empty(&self) -> bool {
        self.items.is_empty()
    }

    pub fn len(&self) -> usize {
        self.items.len()
    }
}

pub struct AxisLabels {
    pub leading: &'static str,
    pub key: &'static str,
    pub trailing: &'static str,
    pub unit: &'static str,
}

pub fn axis_labels(by_columns: bool) -> AxisLabels {
    if by_columns {
        AxisLabels {
            leading: "左侧固定列数",
            key: "关键行序号",
            trailing: "右侧固定列数",
            unit: "列",
        }
    } else {
        AxisLabels {
            leading: "表头行数",
            key: "关键列序号",
            trailing: "表尾行数",
            unit: "行",
        }
    }
}

pub fn validate_parameters(
    max_size: u32,
    max_key: u32,
    leading: i64,
    key: i64,
    trailing: i64,
    by_columns: bool,
) -> Result<()> {
    let labels = axis_labels(by_columns);
    if leading < 0 || trailing < 0 {
        return Err(Error::msg(format!(
            "{}和{}不能为负数。",
            labels.leading, labels.trailing
        )));
    }
    if leading + trailing >= i64::from(max_size) {
        return Err(Error::msg(format!(
            "{}与{}之和必须小于工作表总{}数。",
            labels.leading, labels.trailing, labels.unit
        )));
    }
    if key < 1 || key > i64::from(max_key) {
        return Err(Error::msg(format!(
            "{}必须在 1 到 {} 之间。",
            labels.key, max_key
        )));
    }
    Ok(())
}

pub fn included_indices(max_size: u32, group: &[u32], leading: u32, trailing: u32) -> Vec<u32> {
    let mut out: Vec<u32> = (1..=leading).collect();
    out.extend(group.iter().copied());
    if trailing > 0 && max_size >= trailing {
        out.extend((max_size - trailing + 1)..=max_size);
    }
    out
}

/// `entries` are `(normalized key, source index)` in sheet order. `None` is the blank key.
pub fn assemble_groups(entries: Vec<(Option<String>, u32)>) -> Groups {
    let mut items: Vec<(String, Vec<u32>)> = Vec::new();
    let mut position: HashMap<String, usize> = HashMap::new();
    let mut saw_blank = false;
    for (key, index) in entries {
        if key.is_none() {
            saw_blank = true;
        }
        let name = key.unwrap_or_else(|| "\u{0000}".to_string());
        if let Some(slot) = position.get(&name).copied() {
            items[slot].1.push(index);
        } else {
            position.insert(name.clone(), items.len());
            items.push((name, vec![index]));
        }
    }
    let blank = if saw_blank {
        let taken: HashSet<&str> = items.iter().map(|(name, _)| name.as_str()).collect();
        let mut label = "（空白关键字）".to_string();
        while taken.contains(label.as_str()) {
            label.push('_');
        }
        if let Some(item) = items.iter_mut().find(|(name, _)| name == "\u{0000}") {
            item.0.clone_from(&label);
        }
        Some(label)
    } else {
        None
    };
    Groups { items, blank }
}

pub fn select_groups(groups: &Groups, names: Option<&[String]>) -> Result<Groups> {
    let Some(names) = names else {
        return Ok(groups.clone());
    };
    let wanted: Vec<String> = names.iter().map(|name| name.trim().to_string()).collect();
    let have: HashSet<&str> = groups.items.iter().map(|(name, _)| name.as_str()).collect();
    let missing: Vec<&str> = wanted
        .iter()
        .map(String::as_str)
        .filter(|name| !have.contains(name))
        .collect();
    if !missing.is_empty() {
        let shown = missing
            .iter()
            .take(5)
            .copied()
            .collect::<Vec<_>>()
            .join("、");
        let more = if missing.len() > 5 { "等" } else { "" };
        return Err(Error::msg(format!(
            "找不到拆分对象：{shown}{more}。请先预览确认关键字。"
        )));
    }
    let chosen: HashSet<&str> = wanted.iter().map(String::as_str).collect();
    let items = groups
        .items
        .iter()
        .filter(|(name, _)| chosen.contains(name.as_str()))
        .cloned()
        .collect::<Vec<_>>();
    if items.is_empty() {
        return Err(Error::msg("没有选择任何拆分对象。"));
    }
    Ok(Groups {
        items,
        blank: groups.blank.clone(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn select_groups_keeps_order_and_rejects_unknown() {
        let groups = Groups {
            items: vec![
                ("甲".into(), vec![2]),
                ("乙".into(), vec![3]),
                ("丙".into(), vec![4]),
            ],
            blank: None,
        };
        let selected = select_groups(&groups, Some(&["丙".into(), " 甲 ".into()])).unwrap();
        assert_eq!(selected.names(), vec!["甲".to_string(), "丙".to_string()]);
        assert!(select_groups(&groups, None).unwrap().names()[0] == "甲");
        let missing = select_groups(&groups, Some(&["丁".into()])).unwrap_err();
        assert!(missing.to_string().contains("找不到拆分对象：丁"));
        let empty = select_groups(&groups, Some(&[])).unwrap_err();
        assert!(empty.to_string().contains("没有选择"));
    }

    #[test]
    fn blanks_are_distinct_from_the_literal_label() {
        let groups = assemble_groups(vec![
            (None, 2),
            (Some("（空白关键字）".into()), 3),
            (None, 4),
        ]);
        assert_eq!(groups.blank.as_deref(), Some("（空白关键字）_"));
        assert_eq!(groups.items[0].0, "（空白关键字）_");
        assert_eq!(groups.items[0].1, vec![2, 4]);
        assert_eq!(groups.items[1].1, vec![3]);
    }
}
