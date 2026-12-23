//! The rules, by the part of the workbook that they read.

mod calculations;
mod circular;
mod complexity;
mod consistency;
mod data;
mod external;
mod formula_ranges;
mod invisible;
mod lines;
mod names;
mod pii;
mod reading;
mod references;
mod settings;
mod sheets;
mod state;
mod unreadable;
mod validation;
mod vba;
mod vulnerable;

use crate::{Rule, RuleId};

/// Every rule, in the order of their identifiers.
#[must_use]
pub fn all() -> Vec<Box<dyn Rule>> {
    vec![
        Box::new(sheets::ExcessiveSheetCount),
        Box::<consistency::InconsistentFormula>::default(),
        Box::new(pii::PersonalData),
        Box::new(names::BrokenName),
        Box::new(data::ErrorValue),
        Box::new(validation::InvalidData),
        Box::<names::UnusedName>::default(),
        Box::new(names::HiddenName),
        Box::new(names::DuplicateName),
        Box::new(references::HardcodedNumber),
        Box::new(reading::CurrentSheetReference::default()),
        Box::new(reading::DoubleCount),
        Box::new(reading::ReferenceToError::default()),
        Box::<formula_ranges::FormulaInterrupted>::default(),
        Box::<formula_ranges::ReferenceToEmpty>::default(),
        Box::<formula_ranges::LongerReference>::default(),
        Box::new(circular::CircularReference),
        Box::new(calculations::DoubleOperator),
        Box::new(references::ApproximateLookup),
        Box::new(complexity::NestedIf),
        Box::new(complexity::FormulaComplexity),
        Box::new(references::ManySheetReferences),
        Box::new(references::MultipleSheetReference),
        Box::<references::WholeLineReference>::default(),
        Box::new(data::NumberAsText),
        Box::new(data::LongText),
        Box::<data::UnnecessarySpace>::default(),
        Box::<vulnerable::VolatileFunction>::default(),
        Box::<references::ErrorProneFunction>::default(),
        Box::new(vulnerable::LegacyArray),
        Box::<references::DeprecatedFunction>::default(),
        Box::<vulnerable::EmptyStringTest>::default(),
        Box::new(sheets::SimilarSheetNames),
        Box::new(sheets::EmptySheet),
        Box::new(sheets::NonDescriptiveSheetName),
        Box::new(sheets::HiddenSheet),
        Box::new(lines::HiddenLines),
        Box::new(settings::DateSystem1904),
        Box::new(state::CalculationSettings),
        Box::new(state::FileProperties),
        Box::new(state::ConditionalFormatRules),
        Box::new(state::FormulaProtection),
        Box::new(invisible::InvisibleCellValue),
        Box::new(external::ExternalReferences),
        Box::new(settings::Macros),
        Box::new(vba::VbaCode),
        Box::<unreadable::UnreadableFormula>::default(),
    ]
}

/// The identifier of every rule, in the order of [`all`].
#[must_use]
pub fn ids() -> Vec<RuleId> {
    all().iter().flat_map(|rule| rule.ids()).collect()
}

#[cfg(test)]
mod tests {
    use std::collections::HashSet;

    use super::{all, ids};
    use crate::settings::NAMESPACES;

    #[test]
    fn every_rule_names_its_origin() {
        for id in ids() {
            assert!(
                NAMESPACES.iter().any(|namespace| id
                    .strip_prefix(namespace)
                    .is_some_and(|rest| rest.starts_with('/'))),
                "{id}"
            );
        }
    }

    #[test]
    fn every_identifier_belongs_to_one_rule() {
        let all_ids = ids();
        let distinct: HashSet<_> = all_ids.iter().collect();
        assert_eq!(distinct.len(), all_ids.len());
    }

    #[test]
    fn every_rule_leads_its_own_identifiers() {
        for rule in all() {
            assert_eq!(rule.ids()[0], rule.id());
        }
    }
}
