//! The references to another document are calculated from what the file keeps of it, as the
//! oracle calculates them: `external_observations.tsv`, over the package of `observe_external.py`.

#[path = "common/parts.rs"]
mod parts;

use std::error::Error as StdError;

use parts::{REL_NS, package, rels_xml, workbook_xml, worksheet_xml};
use sheetrs_core::{CellPos, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const OBSERVED: &str = include_str!("../../sheetrs-testkit/data/external_observations.tsv");

/// The workbook with the link `[1]` to `Data`, whose `A1` is 5, `A2` 7, `A3` `x`, `B1` true and
/// `A4` `#N/A`.
fn workbook() -> Result<Workbook, Box<dyn StdError>> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let link = format!(
        r#"<externalLink xmlns="{main}"><externalBook xmlns:r="{REL_NS}" r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>5</v></cell><cell r="B1" t="b"><v>1</v></cell></row><row r="2"><cell r="A2"><v>7</v></cell></row><row r="3"><cell r="A3" t="str"><v>x</v></cell></row><row r="4"><cell r="A4" t="e"><v>#N/A</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>"#
    );
    let types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;
    let parts = [
        (
            "xl/workbook.xml",
            workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, "").replace(
                "</workbook>",
                r#"<externalReferences><externalReference r:id="rId2"/></externalReferences></workbook>"#,
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL_NS}/externalLink" Target="externalLinks/externalLink1.xml"/>"#
            )),
        ),
        ("xl/worksheets/sheet1.xml", worksheet_xml("")),
        ("xl/externalLinks/externalLink1.xml", link),
        (
            "xl/externalLinks/_rels/externalLink1.xml.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/externalLinkPath" Target="file:///nowhere/other.xlsx" TargetMode="External"/>"#
            )),
        ),
        ("[Content_Types].xml", types.to_owned()),
        (
            "_rels/.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#
            )),
        ),
    ];
    Ok(sheetrs_xlsx::read(package(&parts)?)?)
}

#[test]
fn references_to_another_document_calculate_from_its_cache() -> Result<(), Box<dyn StdError>> {
    let workbook = workbook()?;
    let context = Context {
        names: &[],
        sheets: Some(&["S1"]),
    };
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 3 },
        now: 0.0,
        resolver: None,
    };
    let differences: Vec<String> = OBSERVED
        .lines()
        .filter_map(|line| {
            let mut fields = line.split('\t');
            let (formula, observed) = (fields.next()?, fields.next()?);
            let shown = match parse(formula, Dialect::Ooxml, context) {
                Ok(expression) => match evaluate(&expression, &site) {
                    sheetrs_core::Value::Number(number) => number.to_string(),
                    sheetrs_core::Value::Text(text) => text.to_string(),
                    sheetrs_core::Value::Bool(flag) => flag.to_string().to_uppercase(),
                    sheetrs_core::Value::Error(kind) => kind.as_text().to_owned(),
                    other => format!("{other:?}"),
                },
                Err(_) => "unread".to_owned(),
            };
            (shown != observed).then(|| format!("{formula}: {shown}, observed {observed}"))
        })
        .collect();
    // The open defects of `docs/specs/formulas/text.md`.
    assert_eq!(
        differences,
        [
            "TYPE([1]Data!A3): 64, observed 1",
            "TYPE([1]Data!A9): 64, observed 1",
            "COUNTIF([1]Data!A1:A9,\"x\"): 1, observed 2",
            "[1]Data!total: unread, observed #NAME?",
        ]
    );
    Ok(())
}
