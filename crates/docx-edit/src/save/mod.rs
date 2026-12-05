pub mod revision_ids;
pub mod sections;
pub mod session;

fn parse_source_part(
    bytes: &[u8],
    path: &str,
    budget: &mut docx_parse::xml::ParseBudget<'_>,
) -> Result<docx_parse::xml::XmlElement, docx_parse::ParseError> {
    let mut document = docx_parse::xml::parse_xml(bytes, path, budget)?;
    if document.roots.len() != 1 {
        return Err(docx_parse::ParseError::Container(format!(
            "expected one XML root in {path}"
        )));
    }
    Ok(document.roots.pop().expect("one XML root"))
}
