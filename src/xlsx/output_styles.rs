//! Collect the style references of the *output* sheets. A custom format can
//! contain arbitrary quoted text, including the name of an excluded group.
use roxmltree::Node;
use std::collections::HashSet;

#[derive(Default)]
pub(super) struct StyleUsage {
    cell: HashSet<usize>,
    differential: HashSet<usize>,
}

fn index(node: Node, attr: &str) -> Option<usize> {
    node.attribute(attr)?.parse().ok()
}

fn records<'a, 'input>(
    root: Node<'a, 'input>,
    group: &'static str,
    record: &'static str,
) -> impl Iterator<Item = Node<'a, 'input>> {
    root.children()
        .filter(move |n| n.has_tag_name(group))
        .flat_map(|n| n.children())
        .filter(move |n| n.has_tag_name(record))
}

impl StyleUsage {
    pub(super) fn include_sheet(&mut self, root: Node) {
        self.cell.insert(0);
        for node in root.descendants().filter(Node::is_element) {
            match node.tag_name().name() {
                "c" | "row" => self.cell.extend(index(node, "s")),
                "col" => self.cell.extend(index(node, "style")),
                _ => self.differential.extend(index(node, "dxfId")),
            }
        }
    }

    pub(super) fn render(&self, xml: &str) -> super::Result<Vec<u8>> {
        let doc = roxmltree::Document::parse(xml)?;
        let root = doc.root_element();
        let mut formats = HashSet::new();
        let mut bases = HashSet::from([0]);
        for (i, xf) in records(root, "cellXfs", "xf").enumerate() {
            if self.cell.contains(&i) {
                formats.extend(index(xf, "numFmtId"));
                bases.extend(index(xf, "xfId"));
            }
        }
        for (i, xf) in records(root, "cellStyleXfs", "xf").enumerate() {
            if bases.contains(&i) {
                formats.extend(index(xf, "numFmtId"));
            }
        }

        // Keep XF indexes and number format IDs stable. Neutralize only codes
        // that are unreachable, leaving the rest of styles.xml byte-for-byte intact.
        let mut unused = Vec::new();
        for (i, dxf) in records(root, "dxfs", "dxf").enumerate() {
            for fmt in dxf.children().filter(|n| n.has_tag_name("numFmt")) {
                if self.differential.contains(&i) {
                    formats.extend(index(fmt, "numFmtId"));
                } else {
                    unused.push(fmt);
                }
            }
        }
        for fmt in records(root, "numFmts", "numFmt") {
            if !index(fmt, "numFmtId").is_some_and(|id| formats.contains(&id)) {
                unused.push(fmt);
            }
        }
        unused.sort_unstable_by_key(|n| n.range().start);
        let mut result = Vec::with_capacity(xml.len());
        let mut start = 0;
        for node in unused {
            if let Some(code) = node.attribute_node("formatCode") {
                let range = code.range_value();
                result.extend_from_slice(&xml.as_bytes()[start..range.start]);
                result.extend_from_slice(b"General");
                start = range.end;
            }
        }
        result.extend_from_slice(&xml.as_bytes()[start..]);
        Ok(result)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn custom_formats_are_scoped_to_all_outputs_and_inherited_styles() {
        let mut usage = StyleUsage::default();
        for sheet in [
            r#"<worksheet><col style="2"/><row s="1"/></worksheet>"#,
            r#"<worksheet><c s="3"/><cfRule dxfId="1"/></worksheet>"#,
        ] {
            usage.include_sheet(roxmltree::Document::parse(sheet).unwrap().root_element());
        }
        let styles = r#"<styleSheet>
            <numFmts count="5">
                <numFmt numFmtId="164" formatCode="row"/>
                <numFmt numFmtId="165" formatCode="column"/>
                <numFmt numFmtId="166" formatCode="cell"/>
                <numFmt numFmtId="167" formatCode="parent"/>
                <numFmt numFmtId="168" formatCode="未选组"/>
            </numFmts>
            <cellStyleXfs><xf/><xf numFmtId="167"/></cellStyleXfs>
            <cellXfs><xf/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166" xfId="1"/><xf numFmtId="168"/></cellXfs>
            <dxfs><dxf><numFmt formatCode="未选组"/></dxf><dxf><numFmt formatCode="active"/></dxf></dxfs>
        </styleSheet>"#;
        let out = String::from_utf8(usage.render(styles).unwrap()).unwrap();
        assert_eq!(out, styles.replace("未选组", "General"));
    }
}
