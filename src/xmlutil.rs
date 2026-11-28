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
        if let Some(end) = rest.find(';') {
            let entity = &rest[..=end];
            let ch = match entity {
                "&amp;" => "&",
                "&lt;" => "<",
                "&gt;" => ">",
                "&quot;" => "\"",
                "&apos;" => "'",
                _ => entity,
            };
            out.push_str(ch);
            rest = &rest[end + 1..];
        } else {
            out.push('&');
            rest = &rest[1..];
        }
    }
    out.push_str(rest);
    out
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
    let inner = rest.rfind("</").map(|pos| rest[..pos].to_string()).unwrap_or_default();
    (open, inner)
}

pub fn element_text(xml: &str, tag: &str) -> Option<String> {
    let start_token = format!("<{tag}");
    let start = xml.find(&start_token)?;
    let after = &xml[start + start_token.len()..];
    let gt = after.find('>')?;
    if after[..gt].trim_end().ends_with('/') {
        return Some(String::new());
    }
    let body = &after[gt + 1..];
    let end_token = format!("</{tag}>");
    let end = body.find(&end_token)?;
    Some(unescape(&body[..end]))
}

pub fn local_name(tag: &str) -> &str {
    tag.rsplit([':', '}']).next().unwrap_or(tag)
}

pub fn ensure_xmlns_r(open: &str) -> String {
    if open.contains("xmlns:r=") {
        return open.to_string();
    }
    let mut tag = parse_start_tag(open);
    tag.attrs.push((
        "xmlns:r".to_string(),
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships".to_string(),
    ));
    render_start_tag(&tag)
}

/// Replace the text of every `<tag>...</tag>` element. Attribute order on the tag is kept.
pub fn map_element_text(xml: &str, tag: &str, mut map: impl FnMut(&str) -> crate::error::Result<String>) -> crate::error::Result<String> {
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    let start_token = format!("<{tag}");
    let end_token = format!("</{tag}>");
    while let Some(pos) = rest.find(&start_token) {
        out.push_str(&rest[..pos]);
        let after = &rest[pos..];
        let Some(gt) = after.find('>') else {
            out.push_str(after);
            return Ok(out);
        };
        let start_tag = &after[..=gt];
        if start_tag.trim_end().ends_with("/>") {
            out.push_str(start_tag);
            rest = &after[gt + 1..];
            continue;
        }
        let body = &after[gt + 1..];
        let Some(end) = body.find(&end_token) else {
            out.push_str(after);
            return Ok(out);
        };
        let mapped = map(&unescape(&body[..end]))?;
        out.push_str(start_tag);
        out.push_str(&escape_text(&mapped));
        out.push_str(&end_token);
        rest = &body[end + end_token.len()..];
    }
    out.push_str(rest);
    Ok(out)
}
