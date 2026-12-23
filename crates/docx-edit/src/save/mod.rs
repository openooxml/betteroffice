pub mod revision_ids;
pub mod sections;
pub mod session;

fn parse_source_part(
    bytes: &[u8],
    path: &str,
    budget: &mut docx_parse::xml::ParseBudget<'_>,
) -> Result<Option<docx_parse::xml::XmlElement>, docx_parse::ParseError> {
    let document = docx_parse::xml::parse_xml(bytes, path, budget)?;
    Ok(document.roots.into_iter().next())
}
