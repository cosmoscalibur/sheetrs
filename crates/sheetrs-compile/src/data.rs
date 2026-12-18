//! The values that go in and out of a compiled workbook, and their JSON.

use serde::ser::{Serialize, SerializeMap, Serializer};
use serde_json::Value as Json;
use sheetrs_core::{ErrorKind, Value, ValueRef};

use crate::Error;

/// What one cell holds.
#[derive(Debug, Clone, PartialEq)]
pub enum Scalar {
    /// Nothing.
    Empty,
    /// A number.
    Number(f64),
    /// A boolean.
    Bool(bool),
    /// Text.
    Text(String),
    /// An error, as its text (`#DIV/0!`).
    Error(String),
}

impl Scalar {
    /// What a cell of the workbook holds, for an output.
    #[must_use]
    pub fn of(value: &ValueRef<'_>) -> Self {
        match value {
            ValueRef::Empty => Self::Empty,
            ValueRef::Number(number) if number.is_finite() => Self::Number(*number),
            ValueRef::Number(_) => Self::Error("#NUM!".to_owned()),
            ValueRef::Bool(flag) => Self::Bool(*flag),
            ValueRef::Text(text) => Self::Text((*text).to_owned()),
            ValueRef::Error(kind) => Self::Error(kind.as_text().to_owned()),
        }
    }

    /// The value as a cell of the workbook holds it.
    #[must_use]
    pub fn to_value(&self) -> Value {
        match self {
            Self::Empty => Value::Empty,
            Self::Number(number) => Value::Number(*number),
            Self::Bool(flag) => Value::Bool(*flag),
            Self::Text(text) => Value::Text(text.as_str().into()),
            Self::Error(text) => Value::Error(ErrorKind::from_text(text)),
        }
    }

    fn from_json(value: &Json) -> Option<Self> {
        match value {
            Json::Null => Some(Self::Empty),
            Json::Bool(flag) => Some(Self::Bool(*flag)),
            Json::Number(number) => number.as_f64().map(Self::Number),
            Json::String(text) => Some(Self::Text(text.clone())),
            Json::Object(map) if map.len() == 1 => match map.get("error") {
                Some(Json::String(text)) => Some(Self::Error(text.clone())),
                _ => None,
            },
            _ => None,
        }
    }
}

impl Serialize for Scalar {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self {
            Self::Empty => serializer.serialize_none(),
            Self::Number(number) => serializer.serialize_f64(*number),
            Self::Bool(flag) => serializer.serialize_bool(*flag),
            Self::Text(text) => serializer.serialize_str(text),
            Self::Error(text) => {
                let mut map = serializer.serialize_map(Some(1))?;
                map.serialize_entry("error", text)?;
                map.end()
            }
        }
    }
}

/// The value of an input or an output: one cell, or the rows of a range.
#[derive(Debug, Clone, PartialEq)]
pub enum Data {
    /// A cell.
    Cell(Scalar),
    /// A range, by rows.
    Table(Vec<Vec<Scalar>>),
}

impl Serialize for Data {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self {
            Self::Cell(scalar) => scalar.serialize(serializer),
            Self::Table(rows) => rows.serialize(serializer),
        }
    }
}

impl Data {
    fn from_json(value: &Json) -> Option<Self> {
        match value {
            Json::Array(rows) => {
                let nested = rows.iter().all(Json::is_array);
                if nested {
                    rows.iter()
                        .map(|row| match row {
                            Json::Array(cells) => cells
                                .iter()
                                .map(Scalar::from_json)
                                .collect::<Option<Vec<_>>>(),
                            _ => None,
                        })
                        .collect::<Option<Vec<_>>>()
                        .map(Self::Table)
                } else {
                    // A flat list is one row or one column, whichever the range is.
                    rows.iter()
                        .map(Scalar::from_json)
                        .collect::<Option<Vec<_>>>()
                        .map(|cells| Self::Table(vec![cells]))
                }
            }
            other => Scalar::from_json(other).map(Self::Cell),
        }
    }
}

/// Named values: what the inputs take or what the outputs give.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Values(pub Vec<(String, Data)>);

impl Serialize for Values {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut map = serializer.serialize_map(Some(self.0.len()))?;
        for (name, data) in &self.0 {
            map.serialize_entry(name, data)?;
        }
        map.end()
    }
}

impl Values {
    /// Reads the input data: a JSON object from name or reference to value, or an object with
    /// that one under `inputs`. A value is a number, a boolean, a text, `null` for an empty cell or
    /// `{"error": "#N/A"}`; a range takes a list of rows.
    ///
    /// # Errors
    ///
    /// [`Error::InputData`] when the text is not such an object.
    pub fn from_json(text: &[u8]) -> Result<Self, Error> {
        let parsed: Json =
            serde_json::from_slice(text).map_err(|error| Error::InputData(error.to_string()))?;
        let Json::Object(mut map) = parsed else {
            return Err(Error::InputData("it is not an object".to_owned()));
        };
        if map.len() == 1
            && let Some(Json::Object(inner)) = map.get("inputs")
        {
            map = inner.clone();
        }
        let mut values = Vec::with_capacity(map.len());
        for (name, value) in &map {
            let data = Data::from_json(value)
                .ok_or_else(|| Error::InputData(format!("the value of {name:?} is not a value")))?;
            values.push((name.clone(), data));
        }
        Ok(Self(values))
    }
}

/// The outputs as the JSON that a program writes.
pub struct Document<'a>(pub &'a Values);

impl Serialize for Document<'_> {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut map = serializer.serialize_map(Some(2))?;
        map.serialize_entry("version", &1)?;
        map.serialize_entry("outputs", self.0)?;
        map.end()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The data that the input `name` has in `values`.
    fn get(values: &Values, name: &str) -> Option<Data> {
        values
            .0
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, data)| data.clone())
    }

    fn read_inputs() -> Values {
        Values::from_json(
            br##"{"S!A1": 1.5, "S!A2": "x", "S!A3": true, "S!A4": null, "S!A5": {"error": "#N/A"},
                  "S!B1:B2": [1, 2], "S!C1:D2": [[1, 2], [3, 4]]}"##,
        )
        .expect("reads")
    }

    #[test]
    fn input_json_reads_a_cell_of_each_scalar() {
        let values = read_inputs();
        assert_eq!(get(&values, "S!A1"), Some(Data::Cell(Scalar::Number(1.5))));
        assert_eq!(
            get(&values, "S!A2"),
            Some(Data::Cell(Scalar::Text("x".to_owned())))
        );
        assert_eq!(get(&values, "S!A3"), Some(Data::Cell(Scalar::Bool(true))));
        assert_eq!(get(&values, "S!A4"), Some(Data::Cell(Scalar::Empty)));
        assert_eq!(
            get(&values, "S!A5"),
            Some(Data::Cell(Scalar::Error("#N/A".to_owned())))
        );
    }

    #[test]
    fn input_json_reads_a_list_as_a_row_of_a_range() {
        assert_eq!(
            get(&read_inputs(), "S!B1:B2"),
            Some(Data::Table(vec![vec![
                Scalar::Number(1.0),
                Scalar::Number(2.0)
            ]]))
        );
    }

    #[test]
    fn input_json_reads_a_list_of_lists_as_the_rows_of_a_range() {
        assert_eq!(
            get(&read_inputs(), "S!C1:D2"),
            Some(Data::Table(vec![
                vec![Scalar::Number(1.0), Scalar::Number(2.0)],
                vec![Scalar::Number(3.0), Scalar::Number(4.0)]
            ]))
        );
    }

    #[test]
    fn input_json_reads_the_inputs_wrapped_in_an_object() {
        let wrapped = Values::from_json(br#"{"inputs": {"S!A1": 2}}"#).expect("reads");
        assert_eq!(wrapped.0.len(), 1);
    }

    #[test]
    fn input_json_that_is_not_an_object_of_cells_is_refused() {
        for text in [
            "[]",
            "3",
            r#"{"S!A1": {"x": 1}}"#,
            r#"{"S!A1": [[1], 2, {"a": 1}]}"#,
            "{",
        ] {
            assert!(Values::from_json(text.as_bytes()).is_err(), "{text}");
        }
    }

    #[test]
    fn outputs_are_written_as_json() {
        let values = Values(vec![
            ("a".to_owned(), Data::Cell(Scalar::Number(0.5))),
            (
                "b".to_owned(),
                Data::Table(vec![vec![
                    Scalar::Empty,
                    Scalar::Bool(true),
                    Scalar::Text("x".to_owned()),
                ]]),
            ),
            (
                "c".to_owned(),
                Data::Cell(Scalar::Error("#DIV/0!".to_owned())),
            ),
        ]);
        let text = serde_json::to_string(&Document(&values)).expect("writes");
        assert_eq!(
            text,
            r##"{"version":1,"outputs":{"a":0.5,"b":[[null,true,"x"]],"c":{"error":"#DIV/0!"}}}"##
        );
    }
}
