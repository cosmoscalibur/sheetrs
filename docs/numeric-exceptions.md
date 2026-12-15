# Numeric exceptions

A number is compared with the oracle's to the bit. The exceptions are the rows of the data file
`crates/sheetrs-testkit/data/numeric_tolerances.tsv`, which this document lists in four tables: a function row approves
a difference of one unit of the last place for every call of the function, a case row approves it for one input, an
exception row is a cap of 2 units or more on one input, and an open row is a cap on one input that is a defect nobody
approved. A function row applies to a formula that is a call of that function at its root, seen through
parentheses, a sign and the `INDEX` that picks one item of its result, whose arguments are data or arithmetic over
data with no call in them (`^` the same, over its operands); `A1+B1+EXP(1)`, `EXP(EXP(1))`, `SUM(A1:B2)^2` and a
text that only mentions a function (`"a^b"`) have no tolerance. The test of a row fails when its case differs by more
or by fewer units than the row says, in `sheetrs-formula`, `sheetrs-calc` (`table_formulas_that_read_each_other_calculate_as_the_oracle_does`) and
`transcendental_functions_give_the_same_bits_on_every_platform`, so a tolerance or a cap is lowered when an improvement allows it.

The functions of the library of mathematics of the platform (`powf`, `exp`, `ln`, `sin`, ...) are called through
`fmath` in `sheetrs-formula`, which delegates to the `libm` crate (pure Rust, MIT, version pinned), so that the engine
gives the same bits on Linux, Windows, macOS and WASM (`transcendental_functions_give_the_same_bits_on_every_platform`). The oracle uses
glibc, whose results differ from those of `libm` in the last places. `fmath::powi` is `libm::pow` with a whole
exponent, which is what the oracle calls for one; `KURT` and `SKEW` multiply explicitly, as the oracle does (`SKEW` as
`d*d*d`, `KURT` as the square of `d*d`).

## Policy

The cause of a difference is isolated by calculating the whole of the tables again with the functions of Rust's
standard library, which call the glibc of the container (the same that the oracle uses), instead of `fmath`.

- **Approved tolerance** (a function row, one unit): the function calls the library of mathematics and none of its
  inputs in the tables is an open defect, so a difference of one unit is approved for every call. A function that does
  not call it (`TREND`, `LINEST`) has no such row: the oracle's order of operations is not reproduced and its
  distance on arbitrary inputs is far over one unit (see the measured caps below).
- **Approved case** (one unit): the function calls the library of mathematics and has an input that is an open defect,
  so the one unit of the other inputs is approved one by one; or the function does not call it, its algorithm is not the
  oracle's and its other inputs differ by more (cause `order of operations`).
- **Approved exception** (from 2 units to under 25, a cap on one input equal to its measurement): glibc leaves no more
  units than the cap and fewer than 25, and either leaves one unit or none (the library is the cause) or the input
  belongs to the distributions, the one family whose results are calculated with `libm` that the maintainer approves as
  such. The financial functions and the matrices and regressions are not approved as families. If glibc leaves more
  units than the engine gives, the cause is not the library.
- **Open defect** (any cap, with the stage formula engine and a technical reason): the rest, among them a difference of one unit
  in a function that does not call the library, and every difference of 25 units or more.

The ceiling of 25 units is the most that the maintainer accepts for an exception. Every function without a row is
exact to the bit.

## The normal distribution

What the oracle calculates for the normal family, found by comparing its bits with the candidates over random
arguments (`the_normal_distribution_functions_agree_with_the_oracle_to_two_units_of_the_last_place` and `gauss_agrees_with_the_oracle_over_random_arguments` in `sheetrs-calc`; the Python of the container, which
calls glibc, gives the oracle's bits for the first three):

- `ERF` and `ERFC` are the `erf` and `erfc` of the library of mathematics, and `NORMSDIST`, `NORM.S.DIST`, `NORMDIST` and
  `NORM.DIST` are `0.5*erfc(-x*0.7071067811865476)`; the engine calls `erf` and `erfc` of `libm` (`fmath`), whose result
  is the oracle's within one unit for `ERF`, and within two for `ERFC` and `NORMSDIST`, which multiply two exponentials in the
  tail. Of the 600 arguments of `the_normal_distribution_functions_agree_with_the_oracle_to_two_units_of_the_last_place`, the calls that differ are listed with their
  units in `oracle_normal_open_defects_erf_last_place_of_the_library.tsv`, `oracle_normal_open_defects_erfc_last_places_of_the_tail.tsv` and `oracle_normal_open_defects_normsdist_last_places_of_the_tail.tsv`, and the test fails when one is calculated as the oracle.
- `NORMSINV`, `NORMINV` and the functions that rest on the quantile give the oracle's bits with the rational
  approximations of the algorithm AS 241 (Wichura, 1988, `PPND16`), published, without a refinement step
  (`functions/normal_inverse.rs`), except two of the 600 probabilities of `the_normal_distribution_functions_agree_with_the_oracle_to_two_units_of_the_last_place` (one unit away, and
  two, listed in `oracle_normal_open_defects_normsinv_probabilities_of_unknown_cause.tsv`), whose cause is not found; a probability of 0 or 1 is `#VALUE!` and one outside 0 to 1 is `Err:502`.
- `GAUSS` is not the distribution function minus a half: the oracle evaluates a series of its own for each stretch of the
  argument, and the series are cut short, so between 0.5 and 1 it differs from the exact value by up to millions of
  units of the last place. From the measures (`functions/gauss.rs`): up to 1 a series in `x` squared with the coefficients
  of the mathematics, of which the one of `x^19` has the opposite sign, to `x^23`; from 1 to 3 the Taylor series around 2
  to the power 23 of the distance; from 3 to 5 the one around 4 to the power 20; from 5 the first five terms of the
  asymptotic expansion of the tail, `0.5 - density/x*(1 - 1/x^2 + 3/x^4 - 15/x^6 + 105/x^8)`. On 3012 random arguments the
  engine is the oracle's to the bit in 97.8% and one unit away in the rest (the coefficients of the oracle's table are not
  recovered to the last digit).
- The option functions (`OPT_PROB_HIT`, `OPT_TOUCH`, `OPT_BARRIER`, `OPT_PROB_INMONEY`) keep the series of `erf` of the previous
  engine for their distribution function: with `0.5*erfc(-x*c)` `OPT_PROB_HIT` is 6 units away. The formula of the oracle
  for one barrier is not `N(a) + exp(2cb)N(b)` with that function (20% of 600 random cases agree to the bit).

## The gamma function and the distributions that rest on it

`GAMMA` and `GAMMALN` are the oracle's to the bit (596 of 600 `GAMMA` and 599 of 600 `GAMMALN` over random arguments from
0.05 to 60, `functions/special.rs`): the approximation of Lanczos with `g = 6.0246800407767296` and the 13 coefficients of
the numerator and denominator that Boost publishes (`lanczos13m53`), evaluated in `z` up to 1 and in `1/z` from there, the
power taken in two halves (`z/2-0.25`) around the division by `exp`, a whole number up to 20 rounded, `x` from 0.5 to 1 as
`gamma(x+1)/x`, from 0 to 0.5 as `gamma(x+2)/(x+1)/x`, and the logarithm as `log(gamma)` up to 171 and from the same sum
with the logarithms beyond. The incomplete gamma function sums its series from `1/a` with each term the one before times
`x` over the next denominator until a term is under half a unit of the last place of the sum, times
`exp(a*ln(x) - x - lnGamma(a))` (148 of 148 random cases of `GAMMADIST`), and from `x > a+1` is one minus that factor times
the continued fraction (427 of 452: the rest differ by one or two units, the form of the fraction that gives the last bit is
not found). The regularized incomplete beta function with the same gamma gives at most 294 of 700 random `BETADIST` to the
bit over every ordering of the logarithms of the beta function, the two conditions of reflection and four tolerances, so the
beta, `T`, `F`, binomial and hypergeometric families keep the caps of the tables.

## Recalculation with glibc of the rows that moved

The rows were recalculated with the functions of Rust's standard library (glibc) in place of `fmath` after the gamma, normal and
`GAUSS` algorithms changed. A row that glibc leaves at one unit or none is of the library: an approved exception when its cap is
under 25 and an open defect with the reason `libm over the ceiling` otherwise; a row of the distributions that glibc leaves at
under 25 units and not over its cap is an exception of that family, with the units glibc leaves; the others are open defects
with the reason `not libm`. The 336 inputs of `distributions_open_defects_last_places.tsv` and `stats_open_defects_test_statistics_last_places.tsv` that still differ: 83 are an error
of another kind, 2 give the oracle's bits with glibc and 238 differ with glibc too (the incomplete beta function and the
quantiles that search over it), so they are not of the library.

## Approved tolerances

| Function | Case | Observed difference (units of the last place) | Cause | Test | Approved tolerance |
| --- | --- | --- | --- | --- | --- |
| `^` | `(-0.001)^(1/3)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `operators_give_the_values_of_the_oracle` | 1 |
| `ACOSH` | `ACOSH("3")` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `ACOTH` | `_xlfn.ACOTH(2)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `ATAN2` | `ATAN2(10,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `ATANH` | `ATANH(-0.5)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `BESSELI` | `BESSELI(0.1,5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `bessel_functions_give_the_values_of_the_oracle` | 1 |
| `BESSELY` | `BESSELY(0.1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `bessel_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.5,10,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.001,10,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.1,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.5,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.9,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.5,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.9,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.9,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.999,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.999,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BETAINV` | `BETAINV(0.999,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,10,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,1,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,5.5,0.1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,5.5,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(5,10,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(2.5,10,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(2.5,10,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(2.5,5.5,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,10,0.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(2.5,5.5,0.1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQDIST` | `CHISQDIST(3.5,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQDIST` | `CHISQDIST(0.1,10,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQDIST` | `CHISQDIST(2,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.1,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.1,10,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.5,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(2,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(2,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(2,2.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(3.5,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(3.5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(3.5,2.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(5,2.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CONVERT` | `CONVERT(10,"Reau","F")` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `convert_gives_the_values_of_the_oracle` | 1 |
| `COSH` | `COSH(-1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `COTH` | `_xlfn.COTH(1+1E-15)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `CSCH` | `_xlfn.CSCH(170)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `DOLLARDE` | `DOLLARDE(1.1,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` | 1 |
| `DURATION` | `DURATION(43831,44562,0.05,0.06,1,0)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `security_and_depreciation_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC` | `ERFC(0.1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC` | `ERFC(3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC` | `ERFC(5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC` | `ERFC(6)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC` | `ERFC(20)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE(0.1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE(3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE(5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE(6)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE(20)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `EXP` | `EXP(1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `FISHER` | `FISHER("0.5")` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `statistical_functions_give_the_values_of_the_oracle` | 1 |
| `FISHERINV` | `FISHERINV(0.5)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `statistical_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(0.1,5,0.5,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(0.1,5,2,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(0.5,0.5,0.5,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(1,0.5,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(2,0.5,2,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(3.5,5,0.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMADIST` | `GAMMADIST(30,10.5,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAUSS` | `_xlfn.GAUSS(-1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAUSS` | `_xlfn.GAUSS(0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAUSS` | `_xlfn.GAUSS(-0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GEOMEAN` | `GEOMEAN({1,1,2,2,3})` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `statistical_functions_give_the_values_of_the_oracle` | 1 |
| `IMARGUMENT` | `IMARGUMENT("-2-3i")` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `engineering_functions_give_the_values_of_the_oracle` | 1 |
| `LOGINV` | `LOGINV(0.5,1,0.5)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.INV` | `_xlfn.LOGNORM.INV(0.5,1,0.5)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `MDURATION` | `MDURATION(43831,44562,0.05,0.06,1,0)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `security_and_depreciation_functions_give_the_values_of_the_oracle` | 1 |
| `NPER` | `NPER(0.05,-100,500)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` | 1 |
| `NPV` | `NPV(0.1,{-100,50,60,70})` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` | 1 |
| `OPT_BARRIER` | `OPT_BARRIER(100,0.2,0.05,0.02,1,100,0,110,0,"c","in","exp")` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `opt_prob_hit_gives_the_values_of_the_oracle` | 1 |
| `OPT_PROB_INMONEY` | `OPT_PROB_INMONEY(100,0.2,0.05,1,100,0,130,"c")` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `opt_prob_hit_gives_the_values_of_the_oracle` | 1 |
| `OPT_TOUCH` | `OPT_TOUCH(100,0.2,0.05,0.02,1,0,110,"dom","in","exp")` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `opt_prob_hit_gives_the_values_of_the_oracle` | 1 |
| `ORG.LIBREOFFICE.FOURIER` | `INDEX(_xlfn.ORG.LIBREOFFICE.FOURIER({1;2;3;4;5},1),2,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `fourier_gives_the_values_of_the_oracle` | 1 |
| `PHI` | `_xlfn.PHI(0.7)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `PRICE` | `PRICE(43831,44562,0.05,0.06,100,2,3)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `security_and_depreciation_functions_give_the_values_of_the_oracle` | 1 |
| `SECH` | `_xlfn.SECH(-1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `SIN` | `SIN(-2.5)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `SINH` | `SINH(170)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `TANH` | `TANH(1+1E-15)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `mathematical_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.001,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.025,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.025,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.1,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.9,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.9,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.9,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.9,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.975,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.975,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.975,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.975,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.999,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.999,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.999,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.999,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `TINV` | `TINV(0.999,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.001,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.025,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.025,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.1,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.9,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.9,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.9,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.9,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.975,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.975,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.975,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.975,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.999,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.999,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.999,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.999,30)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.999,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `VDB` | `VDB(2400,300,10,3,7,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `security_and_depreciation_functions_give_the_values_of_the_oracle` | 1 |
| `WEIBULL` | `WEIBULL(3,0.5,2,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `WEIBULL.DIST` | `_xlfn.WEIBULL.DIST(0.5,0.5,1,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `BESSELK` | `BESSELK(10,0)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `bessel_functions_give_the_values_of_the_oracle` | 1 |
| `CUMIPMT` | `CUMIPMT(0.09,30,125000,1,5,0)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` | 1 |
| `FV` | `FV(0.05,360,-1000)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(0.5,0,0.5,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-0.1,1,2,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-10,1,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(0.5,1,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(0.5,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(1,0,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(1.5,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(3,1,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(10,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(20,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-1,0,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-1,1,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-8,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(40,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(0.7,1,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(TRUE,0,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `OPT_PROB_HIT` | `OPT_PROB_HIT(100,0.2,0.05,1,95,105)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `opt_prob_hit_gives_the_values_of_the_oracle` | 1 |
| `BESSELJ` | `BESSELJ(0.5,0)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `bessel_functions_give_the_values_of_the_oracle` | 1 |
| `CONFIDENCE.NORM` | `_xlfn.CONFIDENCE.NORM(0.05,2,50)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CONFIDENCE.NORM` | `_xlfn.CONFIDENCE.NORM(0.05,2,50.9)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CONFIDENCE` | `CONFIDENCE(0.05,2,50)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `GAMMA` | `_xlfn.GAMMA(-0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.1,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `FINV` | `FINV(0.1,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST(1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORMSDIST` | `NORMSDIST(1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORMDIST` | `NORMDIST(-0.5,-1,0.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST(-1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORMSDIST` | `NORMSDIST(-1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST(0.7,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST(TRUE,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `NORMSDIST` | `NORMSDIST(TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(0.5,0,1,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(0.5,-1,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(1,1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(1,1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(1,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(1,-1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(1,-1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(1,-1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,0,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,0,1,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(3,0,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(3,0,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,1,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(3,1,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(3,1,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,1,0.5,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(3,1,0.5,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(3,1,0.5)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(10,0,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.5,3,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(3.5,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(5,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(10,3,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(30,3,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` | 1 |

## Approved cases

A case is a difference of one unit in a function that calls the library of mathematics and that also has an open
defect, so that no tolerance of the function is approved: the row approves that input alone, and the test fails if its
difference is not one unit. The cases of `TREND` and `LINEST` are of the other kind: the function calls no
function of the library, the difference is the order in which the engine runs the operations of its decomposition, and
other inputs differ by more.

The distance that the engine has on other inputs of these two functions is measured in the section
`Matrix functions: measured caps`.

| Function | Case | Cap (units of the last place) | Cause | Test |
| --- | --- | --- | --- | --- |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,2,3,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,10,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.1,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.1,2,3,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.9,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,10,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.9,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.9,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(1,5.5,0.1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.1,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.5,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.9,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.9,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.9,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.001,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.001,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.5,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.9,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.001,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.001,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.5,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.9,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.1,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.5,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.9,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.9,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.9,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.9,2,50)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `statistical_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,2,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,5,0.5,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,5,2,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,0.5,0.5,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,5,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,10.5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,0.5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,0.5,1,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,0.5,1,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,0.5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,0.5,2,TRUE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,0.5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,1,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,5,0.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,5,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,10.5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,0.5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,1,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,10.5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,10.5,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,2,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,2,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,2,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,2,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,2,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,0.5,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,2,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,2,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,0.5,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,0.5,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,1,1,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,2,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,1,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.05,10,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.05,10,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.05,-3,1000)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(-0.01,5.5,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(-0.01,5.5,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,1,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,5.5,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,5.5,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,-3,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,-3,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,360,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.005,360,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.05,-3,-1000)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PMT` | `PMT(0.05,-3,-1000,500)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,2,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,10,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,10,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,2.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,2.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,2,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,2.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,2.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0.5,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0.5,2,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0.5,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0.5,2.5,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(1,10,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(2,30,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-1,2,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-1,10,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-1,2.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(10,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(10,2.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,2,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,2.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(2,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(2,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(10,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(0.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(0.5,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(0.5,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(0.5,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(0.5,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(0.5,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.1,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0,0.5,0.5,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0,1,1,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,1,1,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,2,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,2,3,TRUE,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,2,3,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,1,1,TRUE,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,1,1,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,2,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,2,3,TRUE,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,2,3,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,10,10,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(1,5,1,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(1,10,10,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(-0.1,1,1,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(-0.1,2,3,TRUE,-1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,0.5,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.1,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.1,2,3,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.3,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.3,1,1,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.3,2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.3,2,3,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(30,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(30,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,1,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(1,2,3,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(1,2.5,3.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,2,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,2,3,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,2.5,3.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,2.5,3.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,1,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.9,10,5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,10.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,10.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,1,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,10.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,10.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,10.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,1,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,10.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH({2,4,6},{1,2,3}),1,3)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH({2,4,6}),1,3)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH({3;5;8;9},{1,2;3,4;5,6;7,9}),2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH({2,4,6},{TRUE,2,3}),1,3)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `IPMT` | `IPMT(0.05,2.5,5,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `IPMT` | `IPMT(0.05,2.5,5,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),1,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),2,2)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),3,2)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `SUM(LOGEST({3,5,8,9},{1,2,3,4}))` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3,5,8,9},{1,2,3,4}),1,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3,5,8,9},{1,2,3,4}),1,2)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),1,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},TRUE,TRUE),1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),3,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),4,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({2,4,6,8,10},{1,2,3,4,5},TRUE,TRUE),1,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),2,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),3,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),1,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),1,2)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),2,1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),3,2)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(0,1,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(0,3,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(1,1,0.1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(1,1,0.1,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(1,3,0.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,1,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,3,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(10,1,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(10,1,0.1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,1,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,3,0.5,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(10,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(0,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(1,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(3,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(10,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(50,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(50,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(0,10,FALSE)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(0,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,3,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,10,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,1,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,10,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,100,FALSE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(50,3,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(50,10,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4},{4,5,6},1,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `statistical_functions_give_the_values_of_the_oracle` |
| `TTEST` | `TTEST({1,2,3,4},{4,5,6},1,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `statistical_functions_give_the_values_of_the_oracle` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9}),1,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9}),2,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),1,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),2,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2}),1,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `LINEST` | `INDEX(LINEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),3,2)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `LINEST` | `INDEX(LINEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),4,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `LINEST` | `INDEX(LINEST({1,2,3},{1,1,1},FALSE,TRUE),2,1)` | 1 | order of operations: the function does not call the library of mathematics and the difference is one unit; the oracle's decomposition is not found (measured on matrices of pseudo-random numbers by `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order` and `linest_and_trend_give_the_bits_of_the_oracle_at_every_order`), so no tolerance of the function is approved | `matrix_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(0.05,1,10,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(0.05,1,10,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(0.05,5,10,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(0.05,5,10,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(-0.01,1,5,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(-0.01,1,5,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(-0.01,5,5,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(-0.01,5,5,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(-0.01,2.5,5,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `PPMT` | `PPMT(-0.01,2.5,5,-1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `RATE` | `RATE(10,100,1000,0,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `financial_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(1,1,0.1)` | 1 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(3,1,0.1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(3,3,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(10,1,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(10,1,0.1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(2.5,1,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(2.5,3,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(1,10,0.5,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(2.5,5.5,0.1,TRUE)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,0.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,0.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.1,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.1,0.5,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.1,0.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.1,0.5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.1,2,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.1,2,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.1,2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.1,2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,2,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,2,0.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,2,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,5,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.001,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.001,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.1,1)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.1,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.1,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.1,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.1,2.5)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.5,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.5,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.5,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.5,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.9,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.9,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.9,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.9,10)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,1,2)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.9,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4},{4,5,6},2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `statistical_functions_give_the_values_of_the_oracle` |
| `TTEST` | `TTEST({1,2,3,4},{4,5,6},2,3)` | 1 | `libm`: the function calls the library of mathematics and the difference is one unit | `statistical_functions_give_the_values_of_the_oracle` |

## Matrix functions: measured caps

What the oracle gives on matrices of pseudo-random numbers (12 of each order, numbers
between -9 and 9 with up to six decimals, `oracle_matrices` in `sheetrs-calc`) measures that distance, in units of the
last place of the worst cell:

| Function | Order of the matrix | Cells | Exact | Worst |
| --- | --- | --- | --- | --- |
| `LINEST` with statistics (two or more variables, one degree of freedom) | 4 | 180 | 88 | 101 |
| `LINEST` with statistics | 5 | 240 | 126 | 19 |
| `LINEST` with statistics | 6 | 300 | 151 | 90 |
| `TREND` of several variables | 4 | 48 | 10 | 165 |
| `TREND` of several variables | 5 | 60 | 14 | 52 |
| `TREND` of several variables | 6 | 72 | 9 | 87 |

`MINVERSE` and `MDETERM` are the oracle's to the bit on these matrices (orders 2 to 6, `minverse_and_mdeterm_give_the_bits_of_the_oracle_at_every_order`, and
orders 2 to 8 on 720 matrices of `proptest` offline): the elimination of the decomposition updates an entry as the
pivot times it, minus the entry under the pivot times the one over it, over the pivot, and both substitutions add the
entry of the right side and the products, in that order, with a compensated sum.

The distances of `LINEST` and `TREND` are over the ceiling of 25 units of an exception, so they are open defects of the
two functions as a whole, with the measured cap above. The oracle's QR decomposition is not reproduced: the
Householder reflections of the engine with plain sums and with compensated sums (the latter gives 51, 30 and 192 units
for `LINEST` and 165, 58 and 58 for `TREND`, no better as a whole) are not the oracle's bits.

## Approved exceptions

Recorded exceptions from 2 units to under 25 of the last place, each a cap on one input equal to its measured
difference, in two classes: those where glibc leaves one unit or none, and those of the distributions, the family that
the maintainer approves as derived from `libm` (see the policy above). The probe of the oracle gives values, not the
algorithm of glibc, so a `libm` difference cannot be removed without another implementation of its functions that has
the oracle's bits.

Observed in these functions: the same calculation recomputed with the C library of the oracle's container (Python
`math`, which calls glibc) gives the oracle's bits, or comes within one unit of them.

- **`LOG`.** The oracle's `LOG(x)` is `ln(x)/ln(10)` (its `LOG(170)` and `LOG(0.000001)` differ from its `LOG10`, as the
  quotient does). `ln(3)` is `1.0986122886681096` in `libm` and `1.0986122886681098` in glibc; the quotient with glibc is
  the oracle's `0.47712125471966244` for `LOG("3")`.
- **`CSC`.** The oracle's `SIN(-2.5)` is `-0.5984721441039565` and `libm` gives `-0.5984721441039564`; the reciprocal of
  glibc's sine is the oracle's `CSC(-2.5)`, `-1.6709215455586797`.
- **`T.TEST`, `TTEST`.** The algorithm of the engine (Lanczos `ln_gamma`, continued fraction of the incomplete beta, the
  statistic and the degrees of freedom of type 3) recomputed with glibc gives the oracle's `0.07218310240838277` for
  `{1,"a",3}` against `{4,5,6}` with one tail; with two tails the oracle's result is twice that one.
- **`IRR`.** The iteration (next paragraph) is the oracle's, and what differs is `pow`: `libm::pow` and glibc's differ at
  `POWER(0.7544721779171175,4)`, `POWER(1.048731485743604,3)` and `POWER(1.048731485743604,5)`, arguments of the
  iteration of `IRR({-100,0,0,0,121},-0.5)`, and the iteration recomputed with glibc gives the oracle's bits for the
  `IRR` inputs of `financial_observations.tsv`.
- **`PMT`, `IPMT`, `PPMT`, `CUMIPMT`, `CUMPRINC`, `RATE`.** `PMT` is `-(fv + pv*exp(n*ln1p(r)))*r/((1 + r*t)*expm1(n*ln1p(r)))`:
  recomputed with glibc it gives the oracle's bits in the 39 of 39 random inputs with the payments at the end
  (`t` = 0), and in 18 of 41 with them at the start; no arrangement of the terms that was tried reproduces the rest. The
  balance of `IPMT`, `PPMT`, `CUMIPMT` and `CUMPRINC` is the future value with `pow`, and with `t` = 0 those functions
  differ from the oracle in 1 of 40 inputs. `PV` is `-(fv*(1+r)^-n + pmt*(1 - (1+r)^(-n+t))/r + pmt*t)`: recomputed with
  glibc it gives the oracle's bits in 260 of 260 inputs, and what differs in the engine is `libm::pow`. `RATE` is Newton's
  method with the series and its derivative written apart; the payments at the start are moved into the present and the
  future value (`fv - pmt*t`, `pv + pmt*t`) and the balance is that of payments at the end; `(1+x)^n` is
  `(1+x)^(n-1)*(1+x)` for a whole number of periods and a `pow` of its own for a fraction; the series is the limit
  (`n`, `n(n-1)/2`) only at `x == 0`, so a guess of `1E-20` gives `3E-20` as the oracle does; the answer is the first
  iterate whose step is under `1e-7` or the one at which the balance is under `1e-14`; a number of periods that is not
  over 0 is `Err:502`. Recalculated with glibc this gives the oracle's bits in the 25 inputs of the table with a
  number of periods over 0 but `RATE(10,-100,0,100)`, whose answer is the root at -1 where the iterate has 5 units of
  noise; with `libm::pow` the cases that remain are `RATE(12,-50,500,0,1)` (9 units), `RATE(12,-50,500,100)` and
  `RATE(10.5,-100,1000)` (490 units), the three with the cause isolated as `pow`. `XIRR` is Newton's method with the
  analytic derivative (`-(d/365) * flow / (1+x)^(d/365 + 1)`), stopping when the step or the value is at most `1e-10`
  after at most 50 iterations, with no condition on the order of the dates; with glibc it gives the oracle's bits in all
  the cases of the table, and with `libm::pow` it is 4 units off in one.

**`IRR`.** The oracle iterates Newton's method on the net present value (each term `flow / (1 + rate)^i`, its derivative
`-i * flow / (1 + rate)^(i + 1)`), adds the terms with its compensated sum (`Sum`), and answers the iterate at which the
step first falls under `1e-7` (the iterates of the measured inputs bound that step between `3.2e-8` and `1.03e-7`, and
`IRR({-100,110},-0.9999999)` stops at a step of `9.99999908e-8`). It is `Err:523` when that does not happen in 20
iterations (`IRR({-100,110},g)` with `g = -1 + 5.1e-5` takes 20 and answers, with `g = -1 + 3.3e-5` takes 21 and is
`Err:523`). `IRR_STEP` and `IRR_ITERATIONS` in `financial.rs` hold both.

| Function | Case | Cap (units of the last place) | Cause | Test |
| --- | --- | --- | --- | --- |
| `BETAINV` | `BETAINV(0.001,1,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.001,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.001,0.5,0.5)` | 11 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 11 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.1,0.5,0.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.1,10,10)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.5,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.999,2,3)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETAINV` | `BETAINV(0.999,10,10)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,1,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,0.5,0.5)` | 11 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 11 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,10,10,-1,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.1,0.5,0.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.1,10,10)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,5,1,-1,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,10,10,-1,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.9,2,3,-1,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,2,3)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,2,3,-1,2)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,0.5,0.5,-1,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,5,1,-1,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,10,10)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.INV` | `_xlfn.BETA.INV(0.999,10,10,-1,2)` | 14 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(0,10,0.5,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(0,5.5,0.5,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(0,5.5,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(1,10,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(1,5.5,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(3,10,0.5,TRUE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(3,10,0.1,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(3,5.5,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(5,10,0.5,TRUE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(5,10,0.1,TRUE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(2.5,10,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,10,0.5,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,5.5,0.5,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,5.5,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,100,0.5,FALSE)` | 15 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 15 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,100,0.1,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,10,0.5,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,10,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,10,0.1,FALSE)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,5.5,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(1,5.5,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(3,10,0.5,TRUE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(3,10,0.5,FALSE)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(3,10,0.1,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(3,10,0.1,FALSE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(3,5.5,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(3,5.5,0.1,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(5,10,0.5,TRUE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(5,10,0.1,TRUE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(5,10,0.1,FALSE)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(5,5.5,0.1,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(10,10,0.1,FALSE)` | 20 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 20 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(2.5,10,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(2.5,10,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIINV` | `CHIINV(0.999,3)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.5,10,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(2,10,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(5,10,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(10,10,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(30,1,FALSE)` | 17 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 17 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(30,10,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.1,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.9,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQINV` | `CHISQINV(0.999,3)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.1,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.9,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.999,3)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.999,3)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMADIST` | `GAMMADIST(1,0.5,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,2,2,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,10.5,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,10.5,1,FALSE)` | 17 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 17 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,5,2,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.5,10.5,2,FALSE)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,5,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,10.5,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,10.5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,0.5,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,5,1,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,10.5,2,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,0.5,0.5,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,0.5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,10.5,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(3.5,10.5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,0.5,0.5,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,2,0.5,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,5,0.5,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,5,1,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(5,5,2,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,0.5,0.5,FALSE)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,0.5,1,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,1,0.5,FALSE)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,5,1,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,5,2,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,10.5,0.5,FALSE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,10.5,1,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,10.5,2,FALSE)` | 11 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 11 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,0.5,0.5,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,0.5,1,FALSE)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,0.5,2,FALSE)` | 17 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 17 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,1,0.5,FALSE)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,2,0.5,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,2,1,FALSE)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,2,2,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,5,1,FALSE)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 18 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,5,2,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,10.5,0.5,FALSE)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,10.5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(30,10.5,2,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(1,0.5,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,0.5,1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,0.5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `LOGNORMDIST` | `LOGNORMDIST(1,1,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `LOGNORMDIST` | `LOGNORMDIST(1,1,0.5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NORMDIST` | `NORMDIST(-2,-1,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NORMSDIST` | `NORMSDIST(-2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST(-2,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,3,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,3,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,30,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(0.5,30,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,1,1)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,1,2)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,3,1)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,3,2)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,3,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,3,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,10,1)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,10,2)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,1,1)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,1,2)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,2,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,2,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,3,1)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 19 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,3,2)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 19 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,2.5,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(3.5,2.5,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(10,1,1)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(10,1,2)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0,3,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0.5,3,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(0.5,30,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(1,1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(1,3,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(1,10,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(1,30,TRUE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(2,3,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-1,3,TRUE)` | 14 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,2,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,3,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-2,2.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,2,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,3,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,10,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,30,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(3.5,2.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(10,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(10,3,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(10,10,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,1,TRUE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,2,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,3,TRUE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,3,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,10,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(-10,2.5,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(100,1,FALSE)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(100,2,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(100,3,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST` | `_xlfn.T.DIST(100,2.5,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(0.5,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(0.5,30)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,1)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,3)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(2,3)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(2,10)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,1)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,3)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 19 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,2.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,1)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(0.5,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(0.5,30)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,1)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,3)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(2,3)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(2,10)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,1)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,3)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 19 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,2.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,1)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.001,2)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.001,3)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.001,10)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.001,2.5)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.025,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.025,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.025,2.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.1,1)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.1,2)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.1,3)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.1,10)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.1,2.5)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.5,1)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.5,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.5,3)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TINV` | `TINV(0.5,2.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.025,1)` | 20 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 20 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.025,2)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.025,3)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.025,2.5)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.1,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.9,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.975,1)` | 20 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 20 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.975,2)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.975,3)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.975,2.5)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.001,2)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.001,3)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.001,10)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.001,2.5)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.025,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.025,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.025,2.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.1,1)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.1,2)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.1,3)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.1,10)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.1,2.5)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.5,1)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.5,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.5,3)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.5,2.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,0.5,0.5,FALSE)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE,0,1)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0,2,3,TRUE,-1,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0,5,1,TRUE,-1,2)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,0.5,0.5,TRUE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,0.5,0.5,TRUE,0,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,0.5,0.5,TRUE,-1,2)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.1,5,1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.3,0.5,0.5,TRUE,-1,2)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,5,1,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,5,1,TRUE,0,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,5,1,TRUE,-1,2)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE,-1,2)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETA.DIST` | `_xlfn.BETA.DIST(1.5,0.5,0.5,TRUE,-1,2)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.7,0.5,0.5)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.7,0.5,0.5,0,1)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.1,0.5,0.5)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.1,0.5,0.5,0,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.5,5,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BETADIST` | `BETADIST(0.5,5,1,0,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(2,1)` | 4 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(3.5,1)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(10,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(10,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(30,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHIDIST` | `CHIDIST(30,3)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(2,1)` | 4 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(3.5,1)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(10,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(10,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(30,1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(30,3)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CSC` | `_xlfn.CSC(-2.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` |
| `CUMIPMT` | `CUMIPMT(0.09,30,125000,13,24,0)` | 3 | `libm`: recalculated with glibc the engine leaves one unit | `financial_functions_give_the_values_of_the_oracle` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,1,0)` | 16 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,13,24,0)` | 9 | `libm`: recalculated with glibc the engine leaves one unit | `financial_functions_give_the_values_of_the_oracle` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,5,0)` | 16 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,5,1)` | 14 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `EXPON.DIST` | `_xlfn.EXPON.DIST(1,10,FALSE)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,5,10,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,2,3,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,2,3,FALSE)` | 3 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,10,5,TRUE)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,10,5,FALSE)` | 21 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 21 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,2.5,3.5,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(0.5,2.5,3.5,FALSE)` | 3 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(1,1,1,TRUE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(1,2,3,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(1,5,10,TRUE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(1,2.5,3.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,10,5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(2,10,5,FALSE)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 18 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(5,1,1,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(5,2,3,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST` | `_xlfn.F.DIST(5,2.5,3.5,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(0.5,10,5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(0.5,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(0.5,2.5,3.5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(1,1,1)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(1,2,3)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(1,2.5,3.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(2,1,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(2,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(2,5,10)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(2,2.5,3.5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(5,1,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(5,5,10)` | 14 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.9,5,10)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.001,5,10)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.001,10,5)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.1,1,1)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.1,5,10)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.1,10,5)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.5,1,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.9,1,1)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV` | `_xlfn.F.INV(0.9,2,3)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(0.5,10,5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(0.5,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(0.5,2.5,3.5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(1,1,1)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(1,2,3)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(1,2.5,3.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(2,1,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(2,2,3)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(2,5,10)` | 9 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 9 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(2,2.5,3.5)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(5,1,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FDIST` | `FDIST(5,5,10)` | 14 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,10,-1000)` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,10,1000)` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,10,-1000,-1000,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,10,1000,1000,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,-3,-1000)` | 5 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,-3,1000)` | 5 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,-3,-1000,-1000,1)` | 10 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `FV` | `FV(0.05,-3,1000,1000,1)` | 10 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,2,0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,2,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,0.5,0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,0.5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.5,10.5,0.5)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,0.5,0.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,0.5,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,2,0.5)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,2,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,10.5,0.5)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.9,10.5,1)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,10.5,0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,10.5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,2,0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.001,2,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,0.5,0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,0.5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.5,10.5,0.5)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,0.5,0.5)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,0.5,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,2,0.5)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,2,1)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,10.5,0.5)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.9,10.5,1)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.999,10.5,0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GAMMAINV` | `GAMMAINV(0.999,10.5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH({3,5,8,9},{1,2,3,4},{5,6}),1,2)` | 5 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `INDEX(GROWTH(A1:A3,B1:B3),1,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `SUM(GROWTH({3,5,8,9},{1,2,3,4},{5,6}))` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `GROWTH` | `SUM(GROWTH(A1:A3,B1:B3))` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `IRR` | `IRR({-100,30,40,50,60},-0.5)` | 6 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `IRR` | `IRR({-1000,300,400,500,100},-0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `IRR` | `IRR({-100,0,0,0,121})` | 8 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `IRR` | `IRR({-100,0,0,0,121},-0.5)` | 21 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `IRR` | `IRR({10,-100,120},-0.5)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `LOG` | `LOG("3")` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` |
| `LOG` | `LOG("3",10)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` |
| `LOG` | `LOG(8,"3")` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `mathematical_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),4,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),5,2)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),2,1)` | 5 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),2,2)` | 5 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),3,2)` | 7 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),4,1)` | 11 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),5,2)` | 12 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3},{1,2},TRUE,TRUE),1,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3},{1,2},TRUE,TRUE),5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),4,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),5,2)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},TRUE,TRUE),1,2)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),1,2)` | 8 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),2,1)` | 5 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),2,2)` | 7 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),3,2)` | 7 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),4,1)` | 11 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),5,2)` | 12 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `SUM(LOGEST(A1:A3,B1:B3,TRUE,TRUE))` | 11 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),5,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `matrix_functions_give_the_values_of_the_oracle` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,0,0.5,FALSE)` | 6 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,-1,0.5,FALSE)` | 21 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,-1,1,FALSE)` | 8 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(1,1,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(10,-1,0.5,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,1,0.1,TRUE)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(0,1,0.1,TRUE)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(0,3,0.1,TRUE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(0,10,0.5,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(0,10,0.1,FALSE)` | 20 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 20 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(1,3,0.1,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(1,10,0.5,FALSE)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,1,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,3,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,3,0.1,FALSE)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,10,0.5,TRUE)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 19 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(3,10,0.1,FALSE)` | 20 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 20 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(10,1,0.1,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(10,3,0.5,FALSE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(10,3,0.1,TRUE)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 18 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(10,10,0.5,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,3,0.1,TRUE)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,3,0.1,FALSE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NORM.DIST` | `_xlfn.NORM.DIST(-10,1,2,FALSE)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `NORM.DIST` | `_xlfn.NORM.DIST(-2,0,1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NORM.DIST` | `_xlfn.NORM.DIST(-3,1,2,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(1,3,TRUE)` | 3 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(3,3,TRUE)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(0,1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(0,3,TRUE)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(1,100,TRUE)` | 24 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 24 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(3,10,TRUE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(10,10,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(10,100,TRUE)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 18 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(2.5,3,TRUE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON` | `POISSON(2.5,100,TRUE)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,3,TRUE)` | 3 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,3,FALSE)` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,3,TRUE)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(0,1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(0,3,TRUE)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,100,TRUE)` | 24 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 24 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,10,TRUE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,10,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,10,FALSE)` | 14 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,100,TRUE)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 18 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,100,FALSE)` | 11 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 11 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,3,TRUE)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,3,FALSE)` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,10,FALSE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,100,TRUE)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,100,FALSE)` | 11 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 11 units | `distribution_functions_give_the_values_of_the_oracle` |
| `PV` | `PV(0.05,10,-1000,-1000,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PV` | `PV(0.05,10,1000,1000,1)` | 2 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PV` | `PV(0.05,5.5,1000)` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PV` | `PV(0.05,5.5,-1000)` | 3 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PV` | `PV(0.1,-3,1000,1000,1)` | 6 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `PV` | `PV(0.1,-3,-1000,-1000,1)` | 6 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `RATE` | `RATE(12,-50,500,0,1)` | 9 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `GAMMA` | `_xlfn.GAMMA(-1.5)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.1,1,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.5,1,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.9,1,1)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.9,5,10)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.9,10,5)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.999,5,10)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `F.INV.RT` | `_xlfn.F.INV.RT(0.999,10,5)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.1,1,1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.5,1,1)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.9,1,1)` | 8 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 8 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.9,5,10)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.9,10,5)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.999,5,10)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `FINV` | `FINV(0.999,10,5)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(1,3,0.1)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(1,10,0.5)` | 6 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 6 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(3,3,0.1)` | 4 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 4 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(3,10,0.1)` | 20 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 20 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(10,3,0.5)` | 7 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 7 units | `distribution_functions_give_the_values_of_the_oracle` |
| `NEGBINOMDIST` | `NEGBINOMDIST(2.5,3,0.1)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 5 units | `distribution_functions_give_the_values_of_the_oracle` |
| `XIRR` | `XIRR({-100,30,40,50,60},{44927,45000,45100,45200,45300},0.1)` | 4 | `libm`: recalculated with glibc the engine gives the oracle's bits | `financial_functions_give_the_values_of_the_oracle` |
| `OPT_PROB_HIT` | `OPT_PROB_HIT(100,0.2,0.05,1,90,110)` | 2 | `libm`: recalculated with glibc the engine leaves one unit | `opt_prob_hit_gives_the_values_of_the_oracle` |
| `GAMMADIST` | `GAMMADIST(2,0.5,1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.1,3,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(5,3,FALSE)` | 3 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,10)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 15 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,10)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 15 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,10,1)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 15 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(1,10,2)` | 19 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 15 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(2,30)` | 23 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 23 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(2,30)` | 23 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 23 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,30,1)` | 23 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 23 units | `distribution_functions_give_the_values_of_the_oracle` |
| `TDIST` | `TDIST(2,30,2)` | 23 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 23 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.1,30)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `T.INV` | `_xlfn.T.INV(0.9,30)` | 18 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(0,10,0.1,TRUE)` | 5 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 3 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(1,100,0.5,TRUE)` | 22 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 22 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(1,100,0.1,TRUE)` | 12 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 12 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(10,100,0.5,TRUE)` | 13 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 13 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(10,100,0.1,TRUE)` | 10 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 10 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(11,100,0.1,TRUE)` | 14 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 14 units | `distribution_functions_give_the_values_of_the_oracle` |
| `BINOMDIST` | `BINOMDIST(2.5,10,0.1,TRUE)` | 2 | distributions family, derived from `libm` and approved as such by the maintainer; recalculated with glibc the difference stays at 2 units | `distribution_functions_give_the_values_of_the_oracle` |

## Open defects

Differences of more than one unit of the last place, or of any unit in a function that is not approved, which
nobody approved. `cargo test` does not fail for them: the cap is the difference measured for each case, and the test
fails if it grows or shrinks.

- **`OPT_PROB_HIT(100,0.2,0.05,1,90,110)`.** Observed: the formula of the engine recomputed with glibc's `exp`, `log` and
  `erfc` gives the oracle's `0.9907013525341754`, and the same for two other inputs of the table with both
  barriers; with the series of `normal_cdf` as `erfc` the recomputation gives
  `0.9907013525341752` and the engine `0.9907013525341751`. `(100,0.3,0.05,1,90,110)` and `(100,0.2,0.05,1,95,105)` are
  not reproduced by the glibc recomputation. The series of `normal_cdf` is nearer to the oracle than `libm::erfc` for
  `GAUSS(1)`, `NORM.DIST(-2,1,2,TRUE)`, `NORM.INV(0.1,0,1)`, `LOGNORM.INV(0.1,-1,1)` and
  `OPT_PROB_HIT(100,0.2,0.05,1,95,105)`, and farther for this input. Varying the number of images of the series, the order of the sum, the form of the normal
  distribution and the way the two halves are added does not reproduce the oracle's value for two barriers, so what
  differs is the structure of its series and not the order or the library; its expression is not identified.
- **Order of the operations of the oracle in reductions and matrices.** `reductions_over_random_data_match_the_oracle_to_the_bit` (oracle test of
  `sheetrs-calc`) gives random data sets to `SUM`, `SUMSQ`, `PRODUCT`, `AVERAGE`, `COUNT`, `MAX`, `MIN`,
  `AVEDEV`, `KURT`, `SKEW`, `VAR`, `VARP`, `STDEV`, `STDEVP`, `DEVSQ`, `COVAR`, `SLOPE`, `INTERCEPT`, `RSQ`,
  `CORREL` (two references and two numbers as arguments) and to the cells of `LINEST` of one variable with an
  intercept, and compares every result to the bit, which they all match, so those cases have no row here. What the
  probes showed of the oracle is:
  the oracle takes the arguments of `VAR`, `VARP`, `STDEV`, `STDEVP` (and their `A` and `.S` and `.P` forms),
  `DEVSQ`, `PRODUCT` and `SUMSQ` from the last to the first, the cells of each reference in order by column; it adds
  the numbers that give the mean with compensation and the squares of the deviations one after the other without it;
  `SUM` adds each column of a reference apart, with compensation, and then adds the sums; `SKEW` multiplies the sum of
  the cubes by `n`, and divides by `n-1` and then by `n-2`; an error written in the call wins over those of cells,
  the first of them. `LINEST` of one variable with an intercept takes the sums of the deviations from the means with
  compensation, `slope = sxy/sxx`, `intercept = ȳ - slope·x̄`, the explained sum `slope·slope·sxx`, the residual
  sum from the centered values, `sey/sqrt(sxx)` for the error of the slope and `sey·sqrt(1/n + x̄²/sxx)` for the
  error of the intercept. `AGGREGATE` reads its data in the order of the columns with the arguments after the range first (`AGGREGATE(8,0,A1:B3,2)` takes the 2 before the six cells of the range), as the functions of deviation do, and gives the oracle's bits. What stays open is what has no probe that reproduces it: the regressions of several variables and
  those with no intercept (the oracle's Householder decomposition scales each column by its largest entry and
  applies the reflections in an order that the engine does not follow), and the series of `BESSELJ`.

| Function | Case | Cap (units of the last place) | Stage | Test | Technical reason |
| --- | --- | --- | --- | --- | --- |
| `BETA.INV` | `_xlfn.BETA.INV(0.5,0.5,0.5,-1,2)` | 2 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(2,10.5,1,FALSE)` | 2 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(10,2,0.5,FALSE)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `PMT` | `PMT(0.05,360,1000,0,1)` | 22 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 22 units |
| `PMT` | `PMT(0.05,360,-1000,0,1)` | 22 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 22 units |
| `PMT` | `PMT(0.1,360,1000,0,1)` | 19 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 19 units |
| `PMT` | `PMT(0.1,360,-1000,0,1)` | 19 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 19 units |
| `PMT` | `PMT(0.005,10,1000,0,1)` | 2 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `PMT` | `PMT(0.005,10,-1000,0,1)` | 2 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `T.DIST` | `_xlfn.T.DIST(1,3,FALSE)` | 3 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.DIST` | `_xlfn.T.DIST(2,10,FALSE)` | 3 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.DIST` | `_xlfn.T.DIST(-1,1,TRUE)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `T.DIST` | `_xlfn.T.DIST(-1,3,FALSE)` | 3 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.DIST` | `_xlfn.T.DIST(-2,10,FALSE)` | 3 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.DIST` | `_xlfn.T.DIST(100,10,FALSE)` | 32 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 32 units; recalculated with glibc the engine leaves 32 |
| `T.INV` | `_xlfn.T.INV(0.025,10)` | 2 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `T.INV` | `_xlfn.T.INV(0.975,10)` | 2 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,0.5,0.5,TRUE)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,0.5,0.5,TRUE,0,1)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,0.5,0.5,TRUE,-1,2)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `BETADIST` | `BETADIST(0.5,0.5,0.5)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `BETADIST` | `BETADIST(0.5,0.5,0.5,0,1)` | 7 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `CHIDIST` | `CHIDIST(5,1)` | 28 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 28 units; recalculated with glibc the engine leaves 28 |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(5,1)` | 28 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 28 units; recalculated with glibc the engine leaves 28 |
| `F.DIST` | `_xlfn.F.DIST(5,10,5,FALSE)` | 25 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 25 units; recalculated with glibc the engine leaves 25 |
| `GROWTH` | `INDEX(GROWTH({3;5;8;9},{1,2;3,4;5,6;7,9}),1,1)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `GROWTH` | `INDEX(GROWTH({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2}),1,1)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `GROWTH` | `INDEX(GROWTH({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),1,1)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `IPMT` | `IPMT(0.05,5,5,-1000,0,1)` | 8 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 8 units |
| `IPMT` | `IPMT(0.05,5,5,1000,0,1)` | 8 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 8 units |
| `IPMT` | `IPMT(-0.01,5,5,1000,0,1)` | 6 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `IPMT` | `IPMT(-0.01,5,5,-1000,0,1)` | 6 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,FALSE),1,1)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,FALSE),1,2)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),1,1)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),1,2)` | 3 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),2,1)` | 12 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 12 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),2,2)` | 15 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 15 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),5,2)` | 2 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},TRUE,TRUE),1,3)` | 5 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},TRUE,TRUE),5,1)` | 4 | formula engine | `matrix_functions_give_the_values_of_the_oracle` | not libm: measured 4 units |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(1,10,0.1,FALSE)` | 43 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 43 units; recalculated with glibc the engine leaves 43 |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,10,0.1,FALSE)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `POISSON` | `POISSON(2.5,10,TRUE)` | 2 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(10,1,FALSE)` | 11 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(2.5,10,TRUE)` | 2 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `PPMT` | `PPMT(0.05,2.5,5,1000,0,1)` | 2 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `PPMT` | `PPMT(0.05,2.5,5,-1000,0,1)` | 2 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `PPMT` | `PPMT(0.05,1,5,1000,0,1)` | 2 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `PPMT` | `PPMT(0.05,1,5,-1000,0,1)` | 2 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 2 units |
| `PPMT` | `PPMT(0.05,5,5,1000,0,1)` | 3 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `PPMT` | `PPMT(0.05,5,5,-1000,0,1)` | 3 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `RATE` | `RATE(10,-100,0,100)` | 5 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `RATE` | `RATE(12,-50,500,100)` | 781085510708884 | formula engine | `financial_functions_give_the_values_of_the_oracle` | libm over the ceiling: recalculated with glibc the engine gives the oracle's bits; the root is 0 and the iterate that the oracle answers is 8.5E-10 against 9.3E-10 here, so the difference in units of the last place is not a measure of it (the difference is 8E-11) |
| `RATE` | `RATE(10.5,-100,1000)` | 490 | formula engine | `financial_functions_give_the_values_of_the_oracle` | libm over the ceiling: recalculated with glibc the engine gives the oracle's bits; `libm::pow` of a fractional exponent differs from glibc's in the last place and the iteration of Newton's method keeps the difference |
| `NEGBINOMDIST` | `NEGBINOMDIST(1,10,0.1)` | 43 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 43 units; recalculated with glibc the engine leaves 43 |
| `NEGBINOMDIST` | `NEGBINOMDIST(2.5,10,0.1)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `HYPGEOM.DIST` | `_xlfn.HYPGEOM.DIST(4,4,8,20,FALSE)` | 31 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 31 units; recalculated with glibc the engine leaves 31 |
| `MIRR` | `MIRR({-1000,300,400,500,100},0.08,0.1)` | 16 | formula engine | `financial_functions_give_the_values_of_the_oracle` | not libm: measured 16 units |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,0.5,0.5)` | 79 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 79 units; recalculated with glibc the engine leaves 79 |
| `GAMMAINV` | `GAMMAINV(0.999,0.5,0.5)` | 79 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 79 units; recalculated with glibc the engine leaves 79 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,0.5,1)` | 79 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 79 units; recalculated with glibc the engine leaves 79 |
| `GAMMAINV` | `GAMMAINV(0.999,0.5,1)` | 79 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 79 units; recalculated with glibc the engine leaves 79 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,1,0.5)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `GAMMAINV` | `GAMMAINV(0.999,1,0.5)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,1,1)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `GAMMAINV` | `GAMMAINV(0.999,1,1)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,2,0.5)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `GAMMAINV` | `GAMMAINV(0.999,2,0.5)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,2,1)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `GAMMAINV` | `GAMMAINV(0.999,2,1)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,5,0.5)` | 82 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 82 units; recalculated with glibc the engine leaves 80 |
| `GAMMAINV` | `GAMMAINV(0.999,5,0.5)` | 82 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 82 units; recalculated with glibc the engine leaves 80 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.999,5,1)` | 82 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 82 units; recalculated with glibc the engine leaves 80 |
| `GAMMAINV` | `GAMMAINV(0.999,5,1)` | 82 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 82 units; recalculated with glibc the engine leaves 80 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.001,1)` | 60 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 60 units; recalculated with glibc the engine leaves 60 |
| `CHIINV` | `CHIINV(0.001,1)` | 60 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 60 units; recalculated with glibc the engine leaves 60 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.001,2)` | 65 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 65 units; recalculated with glibc the engine leaves 65 |
| `CHIINV` | `CHIINV(0.001,2)` | 65 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 65 units; recalculated with glibc the engine leaves 65 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.001,3)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `CHIINV` | `CHIINV(0.001,3)` | 34 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.001,10)` | 43 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 43 units; recalculated with glibc the engine leaves 41 |
| `CHIINV` | `CHIINV(0.001,10)` | 43 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 43 units; recalculated with glibc the engine leaves 41 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.001,2.5)` | 65 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 65 units; recalculated with glibc the engine leaves 65 |
| `CHIINV` | `CHIINV(0.001,2.5)` | 65 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 65 units; recalculated with glibc the engine leaves 65 |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.999,1)` | 79 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 79 units; recalculated with glibc the engine leaves 79 |
| `CHISQINV` | `CHISQINV(0.999,1)` | 79 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 79 units; recalculated with glibc the engine leaves 79 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.999,1)` | 187 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 187 units; recalculated with glibc the engine leaves 187 |
| `CHIINV` | `CHIINV(0.999,1)` | 187 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 187 units; recalculated with glibc the engine leaves 187 |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.999,2)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `CHISQINV` | `CHISQINV(0.999,2)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.999,2)` | 72 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 72 units; recalculated with glibc the engine leaves 72 |
| `CHIINV` | `CHIINV(0.999,2)` | 72 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 72 units; recalculated with glibc the engine leaves 72 |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.999,10)` | 82 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 82 units; recalculated with glibc the engine leaves 80 |
| `CHISQINV` | `CHISQINV(0.999,10)` | 82 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 82 units; recalculated with glibc the engine leaves 80 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.999,10)` | 73 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 73 units; recalculated with glibc the engine leaves 73 |
| `CHIINV` | `CHIINV(0.999,10)` | 73 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 73 units; recalculated with glibc the engine leaves 73 |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.999,2.5)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `CHISQINV` | `CHISQINV(0.999,2.5)` | 116 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 116 units; recalculated with glibc the engine leaves 116 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.999,2.5)` | 72 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 72 units; recalculated with glibc the engine leaves 72 |
| `CHIINV` | `CHIINV(0.999,2.5)` | 72 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 72 units; recalculated with glibc the engine leaves 72 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(0.5,1E10)` | 50710431253 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 50710431253 units; recalculated with glibc the engine leaves 50710431253 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(0.5,1E10)` | 50710431253 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 50710431253 units; recalculated with glibc the engine leaves 50710431253 |
| `TDIST` | `TDIST(0.5,1E10,1)` | 50710431253 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 50710431253 units; recalculated with glibc the engine leaves 50710431253 |
| `TDIST` | `TDIST(0.5,1E10,2)` | 50710431253 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 50710431253 units; recalculated with glibc the engine leaves 50710431253 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,30)` | 27 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 27 units; recalculated with glibc the engine leaves 27 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,30)` | 27 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 27 units; recalculated with glibc the engine leaves 27 |
| `TDIST` | `TDIST(1,30,1)` | 27 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 27 units; recalculated with glibc the engine leaves 27 |
| `TDIST` | `TDIST(1,30,2)` | 27 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 27 units; recalculated with glibc the engine leaves 27 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(1,1E10)` | 174250475689 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 174250475689 units; recalculated with glibc the engine leaves 174250475689 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(1,1E10)` | 174250475689 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 174250475689 units; recalculated with glibc the engine leaves 174250475689 |
| `TDIST` | `TDIST(1,1E10,1)` | 174250475689 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 174250475689 units; recalculated with glibc the engine leaves 174250475689 |
| `TDIST` | `TDIST(1,1E10,2)` | 174250475689 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 174250475689 units; recalculated with glibc the engine leaves 174250475689 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(2,1E10)` | 103529272730 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 103529272730 units; recalculated with glibc the engine leaves 103529272730 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(2,1E10)` | 103529272730 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 103529272730 units; recalculated with glibc the engine leaves 103529272730 |
| `TDIST` | `TDIST(2,1E10,1)` | 103529272730 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 103529272730 units; recalculated with glibc the engine leaves 103529272730 |
| `TDIST` | `TDIST(2,1E10,2)` | 103529272730 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 103529272730 units; recalculated with glibc the engine leaves 103529272730 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,10)` | 44 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 44 units; recalculated with glibc the engine leaves 44 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,10)` | 44 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 44 units; recalculated with glibc the engine leaves 44 |
| `TDIST` | `TDIST(3.5,10,1)` | 44 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 44 units; recalculated with glibc the engine leaves 44 |
| `TDIST` | `TDIST(3.5,10,2)` | 44 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 44 units; recalculated with glibc the engine leaves 44 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,30)` | 380 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 380 units; recalculated with glibc the engine leaves 380 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,30)` | 380 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 380 units; recalculated with glibc the engine leaves 380 |
| `TDIST` | `TDIST(3.5,30,1)` | 380 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 380 units; recalculated with glibc the engine leaves 380 |
| `TDIST` | `TDIST(3.5,30,2)` | 380 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 380 units; recalculated with glibc the engine leaves 380 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(3.5,1E10)` | 131373481964 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 131373481964 units; recalculated with glibc the engine leaves 131373481964 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(3.5,1E10)` | 131373481964 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 131373481964 units; recalculated with glibc the engine leaves 131373481964 |
| `TDIST` | `TDIST(3.5,1E10,1)` | 131373481964 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 131373481964 units; recalculated with glibc the engine leaves 131373481964 |
| `TDIST` | `TDIST(3.5,1E10,2)` | 131373481964 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 131373481964 units; recalculated with glibc the engine leaves 131373481964 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,2)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,2)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `TDIST` | `TDIST(10,2,1)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `TDIST` | `TDIST(10,2,2)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,3)` | 160 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 160 units; recalculated with glibc the engine leaves 160 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,3)` | 160 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 160 units; recalculated with glibc the engine leaves 160 |
| `TDIST` | `TDIST(10,3,1)` | 160 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 160 units; recalculated with glibc the engine leaves 160 |
| `TDIST` | `TDIST(10,3,2)` | 160 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 160 units; recalculated with glibc the engine leaves 160 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,10)` | 316223 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 316223 units; recalculated with glibc the engine leaves 316223 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,10)` | 316223 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 316223 units; recalculated with glibc the engine leaves 316223 |
| `TDIST` | `TDIST(10,10,1)` | 316223 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 316223 units; recalculated with glibc the engine leaves 316223 |
| `TDIST` | `TDIST(10,10,2)` | 316223 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 316223 units; recalculated with glibc the engine leaves 316223 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,30)` | 184590557 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 184590557 units; recalculated with glibc the engine leaves 184590557 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,30)` | 184590557 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 184590557 units; recalculated with glibc the engine leaves 184590557 |
| `TDIST` | `TDIST(10,30,1)` | 184590557 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 184590557 units; recalculated with glibc the engine leaves 184590557 |
| `TDIST` | `TDIST(10,30,2)` | 184590557 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 184590557 units; recalculated with glibc the engine leaves 184590557 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,2.5)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,2.5)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `TDIST` | `TDIST(10,2.5,1)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `TDIST` | `TDIST(10,2.5,2)` | 52 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 52 units; recalculated with glibc the engine leaves 52 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(10,1E10)` | 4261087451576157277 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4261087451576157277 units; recalculated with glibc the engine leaves 4261087451576157277 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(10,1E10)` | 4265591051203527773 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4265591051203527773 units; recalculated with glibc the engine leaves 4265591051203527773 |
| `TDIST` | `TDIST(10,1E10,1)` | 4261087451576157277 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4261087451576157277 units; recalculated with glibc the engine leaves 4261087451576157277 |
| `TDIST` | `TDIST(10,1E10,2)` | 4265591051203527773 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4265591051203527773 units; recalculated with glibc the engine leaves 4265591051203527773 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(100,1)` | 102 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 102 units; recalculated with glibc the engine leaves 102 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(100,1)` | 102 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 102 units; recalculated with glibc the engine leaves 102 |
| `TDIST` | `TDIST(100,1,1)` | 102 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 102 units; recalculated with glibc the engine leaves 102 |
| `TDIST` | `TDIST(100,1,2)` | 102 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 102 units; recalculated with glibc the engine leaves 102 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(100,2)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(100,2)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `TDIST` | `TDIST(100,2,1)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `TDIST` | `TDIST(100,2,2)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(100,3)` | 112371 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 112371 units; recalculated with glibc the engine leaves 112371 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(100,3)` | 112371 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 112371 units; recalculated with glibc the engine leaves 112371 |
| `TDIST` | `TDIST(100,3,1)` | 112371 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 112371 units; recalculated with glibc the engine leaves 112371 |
| `TDIST` | `TDIST(100,3,2)` | 112371 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 112371 units; recalculated with glibc the engine leaves 112371 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(100,10)` | 464961069110765 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 464961069110765 units; recalculated with glibc the engine leaves 464961069110765 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(100,10)` | 464961069110765 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 464961069110765 units; recalculated with glibc the engine leaves 464961069110765 |
| `TDIST` | `TDIST(100,10,1)` | 464961069110765 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 464961069110765 units; recalculated with glibc the engine leaves 464961069110765 |
| `TDIST` | `TDIST(100,10,2)` | 464961069110765 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 464961069110765 units; recalculated with glibc the engine leaves 464961069110765 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(100,30)` | 4023293685072150380 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4023293685072150380 units; recalculated with glibc the engine leaves 4023293685072150380 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(100,30)` | 4027797284699520876 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4027797284699520876 units; recalculated with glibc the engine leaves 4027797284699520876 |
| `TDIST` | `TDIST(100,30,1)` | 4023293685072150380 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4023293685072150380 units; recalculated with glibc the engine leaves 4023293685072150380 |
| `TDIST` | `TDIST(100,30,2)` | 4027797284699520876 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 4027797284699520876 units; recalculated with glibc the engine leaves 4027797284699520876 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(100,2.5)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(100,2.5)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `TDIST` | `TDIST(100,2.5,1)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `TDIST` | `TDIST(100,2.5,2)` | 5437 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5437 units; recalculated with glibc the engine leaves 5437 |
| `T.INV` | `_xlfn.T.INV(0.001,1)` | 165 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 165 units; recalculated with glibc the engine leaves 165 |
| `T.INV` | `_xlfn.T.INV(0.001,2)` | 264 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 264 units; recalculated with glibc the engine leaves 264 |
| `T.INV` | `_xlfn.T.INV(0.001,3)` | 69 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 69 units; recalculated with glibc the engine leaves 69 |
| `T.INV` | `_xlfn.T.INV(0.001,10)` | 50 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 50 units; recalculated with glibc the engine leaves 48 |
| `T.INV` | `_xlfn.T.INV(0.001,30)` | 72 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 72 units; recalculated with glibc the engine leaves 72 |
| `T.INV` | `_xlfn.T.INV(0.001,2.5)` | 264 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 264 units; recalculated with glibc the engine leaves 264 |
| `T.INV` | `_xlfn.T.INV(0.1,10)` | 5 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `T.INV` | `_xlfn.T.INV(0.9,10)` | 5 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `T.INV` | `_xlfn.T.INV(0.999,1)` | 165 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 165 units; recalculated with glibc the engine leaves 165 |
| `T.INV` | `_xlfn.T.INV(0.999,2)` | 264 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 264 units; recalculated with glibc the engine leaves 264 |
| `T.INV` | `_xlfn.T.INV(0.999,3)` | 69 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 69 units; recalculated with glibc the engine leaves 69 |
| `T.INV` | `_xlfn.T.INV(0.999,10)` | 50 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 50 units; recalculated with glibc the engine leaves 48 |
| `T.INV` | `_xlfn.T.INV(0.999,30)` | 72 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 72 units; recalculated with glibc the engine leaves 72 |
| `T.INV` | `_xlfn.T.INV(0.999,2.5)` | 264 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 264 units; recalculated with glibc the engine leaves 264 |
| `F.INV` | `_xlfn.F.INV(1,2,3)` | 3069203120283189248 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 3069203120283189248 units; recalculated with glibc the engine leaves 3069203120283189248 |
| `F.INV` | `_xlfn.F.INV(1,10,5)` | 1841572600546886534 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 1841572600546886534 units; recalculated with glibc the engine leaves 1841572600546886534 |
| `BINOMDIST` | `BINOMDIST(0,100,0.5,TRUE)` | 205 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 205 units; recalculated with glibc the engine leaves 204 |
| `BINOMDIST` | `BINOMDIST(0,100,0.1,TRUE)` | 163 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 163 units; recalculated with glibc the engine leaves 163 |
| `BINOMDIST` | `BINOMDIST(3,100,0.5,TRUE)` | 151 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 151 units; recalculated with glibc the engine leaves 151 |
| `BINOMDIST` | `BINOMDIST(3,100,0.1,TRUE)` | 155 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 155 units; recalculated with glibc the engine leaves 155 |
| `BINOMDIST` | `BINOMDIST(5,100,0.5,TRUE)` | 75 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 75 units; recalculated with glibc the engine leaves 75 |
| `BINOMDIST` | `BINOMDIST(5,100,0.1,TRUE)` | 26 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 26 units; recalculated with glibc the engine leaves 26 |
| `BINOMDIST` | `BINOMDIST(11,100,0.5,TRUE)` | 32 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 32 units; recalculated with glibc the engine leaves 32 |
| `BINOMDIST` | `BINOMDIST(2.5,100,0.5,TRUE)` | 202 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 202 units; recalculated with glibc the engine leaves 202 |
| `BINOMDIST` | `BINOMDIST(2.5,100,0.1,TRUE)` | 317 | formula engine | `distribution_functions_give_the_values_of_the_oracle` | not libm: measured 317 units; recalculated with glibc the engine leaves 317 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4,5},{2,4,5,4,5},1,1)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `TTEST` | `TTEST({1,2,3,4,5},{2,4,5,4,5},1,1)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4,5},{2,4,5,4,5},1,2)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `TTEST` | `TTEST({1,2,3,4,5},{2,4,5,4,5},1,2)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4,5},{2,4,5,4,5},1,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `TTEST` | `TTEST({1,2,3,4,5},{2,4,5,4,5},1,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4,5},{2,4,5,4,5},2,1)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `TTEST` | `TTEST({1,2,3,4,5},{2,4,5,4,5},2,1)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4,5},{2,4,5,4,5},2,2)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `TTEST` | `TTEST({1,2,3,4,5},{2,4,5,4,5},2,2)` | 6 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 6 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4,5},{2,4,5,4,5},2,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `TTEST` | `TTEST({1,2,3,4,5},{2,4,5,4,5},2,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{4,5,6,7},1,2)` | 48 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 48 units; recalculated with glibc the engine leaves 48 |
| `TTEST` | `TTEST({1,2,3},{4,5,6,7},1,2)` | 48 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 48 units; recalculated with glibc the engine leaves 48 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{4,5,6,7},1,3)` | 33 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 33 units; recalculated with glibc the engine leaves 33 |
| `TTEST` | `TTEST({1,2,3},{4,5,6,7},1,3)` | 33 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 33 units; recalculated with glibc the engine leaves 33 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{4,5,6,7},2,2)` | 48 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 48 units; recalculated with glibc the engine leaves 48 |
| `TTEST` | `TTEST({1,2,3},{4,5,6,7},2,2)` | 48 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 48 units; recalculated with glibc the engine leaves 48 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{4,5,6,7},2,3)` | 33 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 33 units; recalculated with glibc the engine leaves 33 |
| `TTEST` | `TTEST({1,2,3},{4,5,6,7},2,3)` | 33 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 33 units; recalculated with glibc the engine leaves 33 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4},{4,5,6},1,2)` | 8 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 8 units |
| `TTEST` | `TTEST({1,2,3,4},{4,5,6},1,2)` | 8 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 8 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4},{4,5,6},2,2)` | 8 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 8 units |
| `TTEST` | `TTEST({1,2,3,4},{4,5,6},2,2)` | 8 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 8 units |
| `T.TEST` | `_xlfn.T.TEST(A1:A3,B1:B3,1,2)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `TTEST` | `TTEST(A1:A3,B1:B3,1,2)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `T.TEST` | `_xlfn.T.TEST(A1:A3,B1:B3,1,3)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `TTEST` | `TTEST(A1:A3,B1:B3,1,3)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `T.TEST` | `_xlfn.T.TEST(A1:A3,B1:B3,2,2)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `TTEST` | `TTEST(A1:A3,B1:B3,2,2)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `T.TEST` | `_xlfn.T.TEST(A1:A3,B1:B3,2,3)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `TTEST` | `TTEST(A1:A3,B1:B3,2,3)` | 34 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 34 units; recalculated with glibc the engine leaves 34 |
| `T.TEST` | `_xlfn.T.TEST({1,"a",3},{4,5,6},1,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `TTEST` | `TTEST({1,"a",3},{4,5,6},1,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.TEST` | `_xlfn.T.TEST({1,"a",3},{4,5,6},2,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `TTEST` | `TTEST({1,"a",3},{4,5,6},2,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.TEST` | `_xlfn.T.TEST({5,5,5},{1,2,3},1,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({5,5,5},{1,2,3},1,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({5,5,5},{1,2,3},1,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `TTEST` | `TTEST({5,5,5},{1,2,3},1,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `T.TEST` | `_xlfn.T.TEST({5,5,5},{1,2,3},1,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({5,5,5},{1,2,3},1,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({5,5,5},{1,2,3},2,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({5,5,5},{1,2,3},2,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({5,5,5},{1,2,3},2,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `TTEST` | `TTEST({5,5,5},{1,2,3},2,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `T.TEST` | `_xlfn.T.TEST({5,5,5},{1,2,3},2,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({5,5,5},{1,2,3},2,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{5,5,5},1,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({1,2,3},{5,5,5},1,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{5,5,5},1,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `TTEST` | `TTEST({1,2,3},{5,5,5},1,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{5,5,5},1,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({1,2,3},{5,5,5},1,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{5,5,5},2,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({1,2,3},{5,5,5},2,1)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{5,5,5},2,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `TTEST` | `TTEST({1,2,3},{5,5,5},2,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3},{5,5,5},2,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `TTEST` | `TTEST({1,2,3},{5,5,5},2,3)` | 11 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 11 units |
| `T.TEST` | `_xlfn.T.TEST({2,3,9,1,8},{6,5,11,7,5},1,1)` | 16 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 16 units |
| `TTEST` | `TTEST({2,3,9,1,8},{6,5,11,7,5},1,1)` | 16 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 16 units |
| `T.TEST` | `_xlfn.T.TEST({2,3,9,1,8},{6,5,11,7,5},1,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `TTEST` | `TTEST({2,3,9,1,8},{6,5,11,7,5},1,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.TEST` | `_xlfn.T.TEST({2,3,9,1,8},{6,5,11,7,5},1,3)` | 5 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `TTEST` | `TTEST({2,3,9,1,8},{6,5,11,7,5},1,3)` | 5 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `T.TEST` | `_xlfn.T.TEST({2,3,9,1,8},{6,5,11,7,5},2,1)` | 16 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 16 units |
| `TTEST` | `TTEST({2,3,9,1,8},{6,5,11,7,5},2,1)` | 16 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 16 units |
| `T.TEST` | `_xlfn.T.TEST({2,3,9,1,8},{6,5,11,7,5},2,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `TTEST` | `TTEST({2,3,9,1,8},{6,5,11,7,5},2,2)` | 3 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 3 units |
| `T.TEST` | `_xlfn.T.TEST({2,3,9,1,8},{6,5,11,7,5},2,3)` | 5 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `TTEST` | `TTEST({2,3,9,1,8},{6,5,11,7,5},2,3)` | 5 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 5 units |
| `T.TEST` | `_xlfn.T.TEST({1.5,2.5,3.5,10},{2,4,6,9,12},1,2)` | 14 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 14 units |
| `TTEST` | `TTEST({1.5,2.5,3.5,10},{2,4,6,9,12},1,2)` | 14 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 14 units |
| `T.TEST` | `_xlfn.T.TEST({1.5,2.5,3.5,10},{2,4,6,9,12},1,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `TTEST` | `TTEST({1.5,2.5,3.5,10},{2,4,6,9,12},1,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `T.TEST` | `_xlfn.T.TEST({1.5,2.5,3.5,10},{2,4,6,9,12},2,2)` | 14 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 14 units |
| `TTEST` | `TTEST({1.5,2.5,3.5,10},{2,4,6,9,12},2,2)` | 14 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 14 units |
| `T.TEST` | `_xlfn.T.TEST({1.5,2.5,3.5,10},{2,4,6,9,12},2,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `TTEST` | `TTEST({1.5,2.5,3.5,10},{2,4,6,9,12},2,3)` | 10 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 10 units |
| `T.TEST` | `_xlfn.T.TEST(L1:L9,M1:M9,1,1)` | 998 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 998 units; recalculated with glibc the engine leaves 998 |
| `TTEST` | `TTEST(L1:L9,M1:M9,1,1)` | 998 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 998 units; recalculated with glibc the engine leaves 998 |
| `T.TEST` | `_xlfn.T.TEST(L1:L9,M1:M9,1,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `TTEST` | `TTEST(L1:L9,M1:M9,1,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `T.TEST` | `_xlfn.T.TEST(L1:L9,M1:M9,1,3)` | 109 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 109 units; recalculated with glibc the engine leaves 109 |
| `TTEST` | `TTEST(L1:L9,M1:M9,1,3)` | 109 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 109 units; recalculated with glibc the engine leaves 109 |
| `T.TEST` | `_xlfn.T.TEST(L1:L9,M1:M9,2,1)` | 998 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 998 units; recalculated with glibc the engine leaves 998 |
| `TTEST` | `TTEST(L1:L9,M1:M9,2,1)` | 998 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 998 units; recalculated with glibc the engine leaves 998 |
| `T.TEST` | `_xlfn.T.TEST(L1:L9,M1:M9,2,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `TTEST` | `TTEST(L1:L9,M1:M9,2,2)` | 110 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 110 units; recalculated with glibc the engine leaves 110 |
| `T.TEST` | `_xlfn.T.TEST(L1:L9,M1:M9,2,3)` | 109 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 109 units; recalculated with glibc the engine leaves 109 |
| `TTEST` | `TTEST(L1:L9,M1:M9,2,3)` | 109 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 109 units; recalculated with glibc the engine leaves 109 |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.05,2,50)` | 7 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.05,2,2)` | 9 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 9 units |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.05,2,50.9)` | 7 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 7 units |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.01,10,1000)` | 63 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 63 units; recalculated with glibc the engine leaves 63 |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.05,2,1E6)` | 205438 | formula engine | `statistical_functions_give_the_values_of_the_oracle` | not libm: measured 205438 units; recalculated with glibc the engine leaves 205438 |
