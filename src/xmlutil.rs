//! Small XML helpers for rewriting OOXML without giving up the bytes we do not understand.

pub fn escape_text(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            _ => out.push(ch),
        }
    }
    out
}

pub fn escape_attr(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            '\t' => out.push_str("&#9;"),
            _ => out.push(ch),
        }
    }
    out
}

pub fn unescape(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(pos) = rest.find('&') {
        out.push_str(&rest[..pos]);
        rest = &rest[pos..];
        let body = &rest[1..];
        if let Some(end) = body.find(';') {
            let inner = &body[..end];
            if !inner.is_empty() && !inner.contains('&') && !inner.contains('<') {
                if let Some(decoded) = decode_entity(inner) {
                    out.push(decoded);
                    rest = &body[end + 1..];
                    continue;
                }
            }
        }
        out.push('&');
        rest = &rest[1..];
    }
    out.push_str(rest);
    out
}

fn decode_entity(inner: &str) -> Option<char> {
    match inner {
        "amp" => Some('&'),
        "lt" => Some('<'),
        "gt" => Some('>'),
        "quot" => Some('"'),
        "apos" => Some('\''),
        _ => {
            let num = inner.strip_prefix('#')?;
            let code = if let Some(hex) = num.strip_prefix('x').or_else(|| num.strip_prefix('X')) {
                if hex.is_empty() {
                    return None;
                }
                u32::from_str_radix(hex, 16).ok()?
            } else {
                if num.is_empty() {
                    return None;
                }
                num.parse::<u32>().ok()?
            };
            if code == 0 {
                return None;
            }
            char::from_u32(code)
        }
    }
}

#[derive(Clone, Debug)]
pub struct StartTag {
    pub name: String,
    pub attrs: Vec<(String, String)>,
    pub self_closing: bool,
}

pub fn parse_start_tag(open: &str) -> StartTag {
    let trimmed = open.trim();
    let mut body = trimmed.trim_start_matches('<').trim_end();
    let self_closing = body.ends_with("/>");
    if self_closing {
        body = body.trim_end_matches("/>").trim_end();
    } else {
        body = body.trim_end_matches('>').trim_end();
    }
    let mut chars = body.chars().peekable();
    let mut name = String::new();
    while let Some(ch) = chars.peek().copied() {
        if ch.is_whitespace() {
            break;
        }
        name.push(ch);
        chars.next();
    }
    let rest: String = chars.collect();
    StartTag {
        name,
        attrs: parse_attrs(&rest),
        self_closing,
    }
}

pub fn parse_attrs(input: &str) -> Vec<(String, String)> {
    let mut attrs = Vec::new();
    let chars: Vec<char> = input.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        if i >= chars.len() {
            break;
        }
        let start = i;
        while i < chars.len() && chars[i] != '=' && !chars[i].is_whitespace() {
            i += 1;
        }
        let name: String = chars[start..i].iter().collect();
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        if i >= chars.len() || chars[i] != '=' {
            break;
        }
        i += 1;
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        if i >= chars.len() {
            break;
        }
        let quote = chars[i];
        if quote != '"' && quote != '\'' {
            break;
        }
        i += 1;
        let value_start = i;
        while i < chars.len() && chars[i] != quote {
            i += 1;
        }
        let value: String = chars[value_start..i].iter().collect();
        if i < chars.len() {
            i += 1;
        }
        if !name.is_empty() {
            attrs.push((name, unescape(&value)));
        }
    }
    attrs
}

pub fn render_start_tag(tag: &StartTag) -> String {
    let mut out = format!("<{}", tag.name);
    for (name, value) in &tag.attrs {
        out.push(' ');
        out.push_str(name);
        out.push_str("=\"");
        out.push_str(&escape_attr(value));
        out.push('"');
    }
    if tag.self_closing {
        out.push_str("/>");
    } else {
        out.push('>');
    }
    out
}

pub fn attr<'a>(attrs: &'a [(String, String)], name: &str) -> Option<&'a str> {
    attrs
        .iter()
        .find(|(key, _)| key == name)
        .map(|(_, value)| value.as_str())
}

pub fn set_attr(attrs: &mut Vec<(String, String)>, name: &str, value: impl Into<String>) {
    let value = value.into();
    if let Some((_, slot)) = attrs.iter_mut().find(|(key, _)| key == name) {
        *slot = value;
    } else {
        attrs.push((name.to_string(), value));
    }
}

pub fn remove_attr(attrs: &mut Vec<(String, String)>, name: &str) {
    attrs.retain(|(key, _)| key != name);
}

/// Split an element slice into its start tag (including `>`) and the inner XML.
pub fn open_and_inner(element: &str) -> (String, String) {
    let bytes = element.as_bytes();
    let mut i = 0;
    let mut quote = 0u8;
    while i < bytes.len() {
        let ch = bytes[i];
        if quote != 0 {
            if ch == quote {
                quote = 0;
            }
        } else if ch == b'"' || ch == b'\'' {
            quote = ch;
        } else if ch == b'>' {
            i += 1;
            break;
        }
        i += 1;
    }
    let open = element[..i].to_string();
    if open.trim_end().ends_with("/>") {
        return (open, String::new());
    }
    let rest = &element[i..];
    let inner = rest
        .rfind("</")
        .map(|pos| rest[..pos].to_string())
        .unwrap_or_default();
    (open, inner)
}

/// Find the start index of `<tag` where the character immediately after `tag` is `>`, `/`,
/// or ASCII whitespace, preventing prefix collisions like `<f` matching `<family/>` or
/// `<formula` matching `<formula1>`.
pub fn find_tag_start(xml: &str, tag: &str) -> Option<usize> {
    let bytes = xml.as_bytes();
    let needle = format!("<{tag}");
    let mut offset = 0;
    while let Some(rel) = xml[offset..].find(&needle) {
        let pos = offset + rel;
        let after = pos + needle.len();
        if let Some(&next) = bytes.get(after) {
            if matches!(next, b'>' | b'/' | b' ' | b'\t' | b'\r' | b'\n') {
                return Some(pos);
            }
        }
        offset = pos + 1;
    }
    None
}

/// Find the closing `>` of a start tag beginning at `xml[0]`, ignoring `>` inside single or
/// double quoted attribute values.
pub fn find_tag_end(xml: &str) -> Option<usize> {
    let bytes = xml.as_bytes();
    let mut quote = 0u8;
    for (i, &ch) in bytes.iter().enumerate() {
        if quote != 0 {
            if ch == quote {
                quote = 0;
            }
        } else if ch == b'"' || ch == b'\'' {
            quote = ch;
        } else if ch == b'>' {
            return Some(i);
        }
    }
    None
}

fn find_close_tag(xml: &str, tag: &str) -> Option<(usize, usize)> {
    let bytes = xml.as_bytes();
    let needle = format!("</{tag}");
    let mut offset = 0;
    while let Some(rel) = xml[offset..].find(&needle) {
        let pos = offset + rel;
        let mut i = pos + needle.len();
        while i < bytes.len() && matches!(bytes[i], b' ' | b'\t' | b'\r' | b'\n') {
            i += 1;
        }
        if bytes.get(i) == Some(&b'>') {
            return Some((pos, i + 1));
        }
        offset = pos + 1;
    }
    None
}

pub fn element_text(xml: &str, tag: &str) -> Option<String> {
    let start = find_tag_start(xml, tag)?;
    let from_open = &xml[start..];
    let gt = find_tag_end(from_open)?;
    if from_open[..gt].trim_end().ends_with('/') {
        return Some(String::new());
    }
    let body = &from_open[gt + 1..];
    let (end, _) = find_close_tag(body, tag)?;
    Some(unescape(&body[..end]))
}

pub fn local_name(tag: &str) -> &str {
    tag.rsplit([':', '}']).next().unwrap_or(tag)
}

const SPREADSHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/// Rewritten sheets use the default SpreadsheetML namespace, including the
/// formula and CF tags we look up by name. Strip only real SpreadsheetML
/// element prefixes, never text, attributes, or names in extension namespaces.
pub fn unprefix_sheet(xml: &str, root: roxmltree::Node) -> Option<String> {
    let mut prefixes = Vec::new();
    for node in root
        .descendants()
        .filter(|n| n.tag_name().namespace() == Some(SPREADSHEET_NS))
    {
        let range = node.range();
        let raw = &xml[range.clone()];
        let qname = raw[1..].split([' ', '/', '>', '\t', '\r', '\n']).next()?;
        let Some((prefix, _)) = qname.split_once(':') else {
            continue;
        };
        let start = range.start + 1;
        prefixes.push(start..start + prefix.len() + 1);
        if !raw.ends_with("/>") {
            let end = range.start + raw.rfind("</")? + 2;
            prefixes.push(end..end + prefix.len() + 1);
        }
    }
    if prefixes.is_empty() {
        return None;
    }
    prefixes.sort_unstable_by_key(|span| span.start);
    let mut normalized = String::with_capacity(xml.len());
    let mut offset = 0;
    for span in prefixes {
        normalized.push_str(&xml[offset..span.start]);
        offset = span.end;
    }
    normalized.push_str(&xml[offset..]);
    Some(normalized)
}

pub fn ensure_xmlns_r(open: &str) -> String {
    let mut tag = parse_start_tag(open);
    tag.name = local_name(&tag.name).to_string();
    tag.self_closing = false;
    set_attr(&mut tag.attrs, "xmlns", SPREADSHEET_NS.to_string());
    if attr(&tag.attrs, "xmlns:r").is_none() {
        tag.attrs.push((
            "xmlns:r".to_string(),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships".to_string(),
        ));
    }
    render_start_tag(&tag)
}

/// Replace the text of every `<tag>...</tag>` element. Attribute order on the tag is kept.
pub fn map_element_text(
    xml: &str,
    tag: &str,
    mut map: impl FnMut(&str) -> crate::error::Result<String>,
) -> crate::error::Result<String> {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(pos) = find_tag_start(rest, tag) {
        out.push_str(&rest[..pos]);
        let after = &rest[pos..];
        let Some(gt) = find_tag_end(after) else {
            out.push_str(after);
            return Ok(out);
        };
        let start_tag = &after[..=gt];
        if start_tag[..gt].trim_end().ends_with('/') {
            out.push_str(start_tag);
            rest = &after[gt + 1..];
            continue;
        }
        let body = &after[gt + 1..];
        let Some((end, close_end)) = find_close_tag(body, tag) else {
            out.push_str(after);
            return Ok(out);
        };
        let mapped = map(&unescape(&body[..end]))?;
        out.push_str(start_tag);
        out.push_str(&escape_text(&mapped));
        out.push_str(&body[end..close_end]);
        rest = &body[close_end..];
    }
    out.push_str(rest);
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unescape_handles_named_and_numeric_entities() {
        assert_eq!(unescape("A&amp;B&lt;C&gt;&quot;&apos;"), "A&B<C>\"'");
        assert_eq!(
            unescape("line1&#10;line2&#x0A;&#x0d;&#9;&#65;"),
            "line1\nline2\n\r\tA"
        );
        assert_eq!(unescape("&#x4E2D;&#25991;"), "中文");
        assert_eq!(
            unescape("keep &unknown; and &amp"),
            "keep &unknown; and &amp"
        );
    }

    #[test]
    fn escape_attr_escapes_control_whitespace() {
        assert_eq!(
            escape_attr("a\nb\rc\td\"&<>"),
            "a&#10;b&#13;c&#9;d&quot;&amp;&lt;&gt;"
        );
    }

    #[test]
    fn tag_matching_respects_boundaries_and_quoted_gt() {
        let xml = r#"<r><family val="2"/><formula1 attr="a>b">A1&gt;0</formula1><formula attr="x>y">B1+1</formula></r>"#;
        assert_eq!(element_text(xml, "f"), None);
        assert_eq!(element_text(xml, "formula").as_deref(), Some("B1+1"));
        assert_eq!(element_text(xml, "formula1").as_deref(), Some("A1>0"));
        let mapped = map_element_text(xml, "formula", |s| Ok(format!("={s}"))).unwrap();
        assert!(mapped.contains(r#"<formula1 attr="a>b">A1&gt;0</formula1>"#));
        assert!(mapped.contains(r#"<formula attr="x>y">=B1+1</formula>"#));
    }
}
