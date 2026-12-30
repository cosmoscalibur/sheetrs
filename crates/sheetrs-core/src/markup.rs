//! Reading the tags of the XML that a package keeps.

/// The value of the attribute `name` of the tag that starts at `tag`, and where its value is.
#[must_use]
pub fn attribute<'t>(tag: &'t str, name: &str) -> Option<(&'t str, std::ops::Range<usize>)> {
    // The attributes are walked one by one, as the value of one may hold the name of another.
    let ends_a_name = |c: char| c.is_ascii_whitespace() || matches!(c, '=' | '/' | '>');
    let mut rest = tag;
    if rest.starts_with('<') {
        rest = &rest[rest.find(|c| c != '/' && ends_a_name(c))?..];
    }
    loop {
        rest = rest.trim_start();
        let (found, after) = rest.split_at(rest.find(ends_a_name)?);
        if found.is_empty() {
            return None;
        }
        let value = after.trim_start().strip_prefix('=')?.trim_start();
        let quote = value.chars().next().filter(|c| matches!(c, '"' | '\''))?;
        let start = tag.len() - value.len() + 1;
        let end = start + tag[start..].find(quote)?;
        if found == name {
            return Some((&tag[start..end], start..end));
        }
        rest = &tag[end + 1..];
    }
}

/// The elements of `xml` that start with `<name ` or `<name>`, as their places in it.
#[must_use]
pub fn spans(xml: &str, name: &str) -> Vec<std::ops::Range<usize>> {
    let (open, close) = (format!("<{name}"), format!("</{name}>"));
    let mut found = Vec::new();
    let mut at = 0;
    while let Some(start) = xml[at..].find(&open).map(|found| at + found) {
        let after = start + open.len();
        at = after;
        if !xml[after..].starts_with(|c: char| c.is_ascii_whitespace() || matches!(c, '>' | '/')) {
            continue;
        }
        let Some(tag_end) = xml[after..].find('>').map(|end| after + end) else {
            break;
        };
        let end = if xml[..tag_end].ends_with('/') {
            tag_end + 1
        } else {
            xml[tag_end..]
                .find(&close)
                .map_or(xml.len(), |found| tag_end + found + close.len())
        };
        found.push(start..end);
        at = end;
    }
    found
}
