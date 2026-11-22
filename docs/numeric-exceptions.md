# Numeric exceptions

A number is compared with the oracle's to the bit. The exceptions are the rows of the data file
`crates/sheetrs-testkit/data/numeric_tolerances.tsv`, which this document lists: a function row approves a
difference of up to the units of the last place it says, an exception row is a cap on one input that is approved up
to 25 units, and an open row is a cap on one input that is a defect nobody approved. A function row applies to a formula that is a call of that function at its root, seen through
parentheses, a sign and the `INDEX` that picks one item of its result, whose arguments are data or arithmetic over
data with no call in them (`^` the same, over its operands); `A1+B1+EXP(1)`, `EXP(EXP(1))`, `SUM(A1:B2)^2` and a
text that only mentions a function (`"a^b"`) have no tolerance. The test of a row fails when its case differs by more
or by fewer units than the row says, in `sheetrs-formula`, `sheetrs-calc` (`tables_calculate_reading_order`) and
`transcendental_bits_platform_independent`, so a tolerance or a cap is lowered when an improvement allows it.

The functions of the library of mathematics of the platform (`powf`, `exp`, `ln`, `sin`, ...) are called through
`fmath` in `sheetrs-formula`, which delegates to the `libm` crate (pure Rust, MIT, version pinned), so that the engine
gives the same bits on Linux, Windows, macOS and WASM (`transcendental_bits_platform_independent`). The oracle uses
glibc, whose results differ from those of `libm` in the last places. `fmath::powi` is `libm::pow` with a whole
exponent, which is what the oracle calls for one (changing it from repeated squaring moved no case of any table);
`KURT` and `SKEW` multiply explicitly, as the oracle does (`SKEW` as `d*d*d`, `KURT` as the square of `d*d`), which
the same tables show.

## Policy

Up to one unit of the last place is approved, from 2026-11-21, for the functions that depend on the library of
mathematics, for iterative methods and for other effects of floating point. Up to 25 units are approved as recorded
exceptions for the families derived from calculations with `libm`: the distributions, the financial functions and the
matrices and regressions (`LOGEST`, `GROWTH`), and for a function whose difference is shown below to come from
`libm`. An exception is a row of one input whose cap is the difference measured for it, so the test fails if the
difference grows or shrinks, and the data file never holds more than 25 units in one. Every other function is exact to
the bit, and more than one unit is an open defect with a stage and a technical reason.

## Approved tolerances

| Function | Case | Observed difference (units of the last place) | Cause | Test | Approved tolerance |
| --- | --- | --- | --- | --- | --- |
| `^` | `(-0.001)^(1/3)` | 1 | `libm` of Rust against glibc | `operators_calculate` | 1 |
| `ACOSH` | `ACOSH("3")` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `ACOTH` | `_xlfn.ACOTH(2)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `ATAN2` | `ATAN2(10,1)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `ATANH` | `ATANH(-0.5)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `BESSELI` | `BESSELI(0.1,5)` | 1 | `libm` of Rust against glibc | `bessel_calculate` | 1 |
| `BESSELY` | `BESSELY(0.1,1)` | 1 | `libm` of Rust against glibc | `bessel_calculate` | 1 |
| `BETAINV` | `BETAINV(0.5,10,10)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `BETA.INV` | `_xlfn.BETA.INV(0.001,2,3,-1,2)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `BINOMDIST` | `BINOMDIST(0,1,0.1,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `BINOM.DIST` | `_xlfn.BINOM.DIST(0,10,0.1,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHIINV` | `CHIINV(0.1,2)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHISQDIST` | `CHISQDIST(3.5,1,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHISQ.DIST` | `_xlfn.CHISQ.DIST(0.1,1,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHISQINV` | `CHISQINV(0.001,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHISQ.INV` | `_xlfn.CHISQ.INV(0.001,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHISQ.INV.RT` | `_xlfn.CHISQ.INV.RT(0.1,2)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CONFIDENCE.T` | `_xlfn.CONFIDENCE.T(0.9,2,50)` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
| `CONVERT` | `CONVERT(10,"Reau","F")` | 1 | `libm` of Rust against glibc | `convert_calculate` | 1 |
| `COSH` | `COSH(-1)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `COTH` | `_xlfn.COTH(1+1E-15)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `CSCH` | `_xlfn.CSCH(170)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `DDB` | `DDB(1000,0,5,2,3)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `DOLLARDE` | `DOLLARDE(1.1,3)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `DURATION` | `DURATION(43831,44562,0.05,0.06,1,0)` | 1 | `libm` of Rust against glibc | `bonds_calculate` | 1 |
| `ERF` | `ERF(0,-0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `ERFC` | `ERFC(0.1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `ERFC.PRECISE` | `_xlfn.ERFC.PRECISE(0.1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `ERF.PRECISE` | `_xlfn.ERF.PRECISE(-0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `EXP` | `EXP(1)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `FISHER` | `FISHER("0.5")` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
| `FISHERINV` | `FISHERINV(0.5)` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
| `GAMMADIST` | `GAMMADIST(1,0.5,0.5,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GAMMA.DIST` | `_xlfn.GAMMA.DIST(0.1,2,1,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GAMMALN` | `GAMMALN(0.1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GAMMALN.PRECISE` | `_xlfn.GAMMALN.PRECISE(0.1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GAUSS` | `_xlfn.GAUSS(-1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GEOMEAN` | `GEOMEAN({1,1,2,2,3})` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
| `IMARGUMENT` | `IMARGUMENT("-2-3i")` | 1 | `libm` of Rust against glibc | `engineering_functions_calculate` | 1 |
| `LOGINV` | `LOGINV(0.5,1,0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `LOGNORMDIST` | `LOGNORMDIST(1,-1,0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `LOGNORM.INV` | `_xlfn.LOGNORM.INV(0.5,1,0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `MDURATION` | `MDURATION(43831,44562,0.05,0.06,1,0)` | 1 | `libm` of Rust against glibc | `bonds_calculate` | 1 |
| `NORMDIST` | `NORMDIST(0,-1,0.5,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORMINV` | `NORMINV(0.3,-3,0.1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORM.INV` | `_xlfn.NORM.INV(0.3,10,2)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORMSDIST` | `NORMSDIST(0.3)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORM.S.DIST` | `_xlfn.NORM.S.DIST(0.3,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORMSINV` | `NORMSINV(0.999)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORM.S.INV` | `_xlfn.NORM.S.INV(0.999)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NPER` | `NPER(0.05,-100,500)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `NPV` | `NPV(0.1,{-100,50,60,70})` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `OPT_BARRIER` | `OPT_BARRIER(100,0.2,0.05,0.02,1,100,0,110,0,"c","in","exp")` | 1 | `libm` of Rust against glibc | `options_calculate` | 1 |
| `OPT_PROB_INMONEY` | `OPT_PROB_INMONEY(100,0.2,0.05,1,100,0,130,"c")` | 1 | `libm` of Rust against glibc | `options_calculate` | 1 |
| `OPT_TOUCH` | `OPT_TOUCH(100,0.2,0.05,0.02,1,0,110,"dom","in","exp")` | 1 | `libm` of Rust against glibc | `options_calculate` | 1 |
| `ORG.LIBREOFFICE.FOURIER` | `INDEX(_xlfn.ORG.LIBREOFFICE.FOURIER({1;2;3;4;5},1),2,2)` | 1 | `libm` of Rust against glibc | `fourier_calculate` | 1 |
| `PHI` | `_xlfn.PHI(0.7)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `PMT` | `PMT(0.005,1,-1000,0,1)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `PPMT` | `PPMT(-0.01,10,10,-1000)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `PRICE` | `PRICE(43831,44562,0.05,0.06,100,2,3)` | 1 | `libm` of Rust against glibc | `bonds_calculate` | 1 |
| `RATE` | `RATE(10,-100,0,0,1)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `SECH` | `_xlfn.SECH(-1)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `SIN` | `SIN(-2.5)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `SINH` | `SINH(170)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `TANH` | `TANH(1+1E-15)` | 1 | `libm` of Rust against glibc | `mathematical_functions_calculate` | 1 |
| `TDIST` | `TDIST(2,1,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `T.DIST` | `_xlfn.T.DIST(0.5,3,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `T.DIST.2T` | `_xlfn.T.DIST.2T(2,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `T.DIST.RT` | `_xlfn.T.DIST.RT(2,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `TINV` | `TINV(0.001,30)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `T.INV` | `_xlfn.T.INV(0.1,3)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `T.INV.2T` | `_xlfn.T.INV.2T(0.001,30)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `VDB` | `VDB(2400,300,10,3,7,1,FALSE)` | 1 | `libm` of Rust against glibc | `bonds_calculate` | 1 |
| `WEIBULL` | `WEIBULL(3,0.5,2,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `WEIBULL.DIST` | `_xlfn.WEIBULL.DIST(0.5,0.5,1,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `BESSELK` | `BESSELK(10,0)` | 1 | `libm` of Rust against glibc | `bessel_calculate` | 1 |
| `BESSELK` | `BESSELK(10,10)` | 1 | `libm` of Rust against glibc | `bessel_calculate` | 1 |
| `BETA.DIST` | `_xlfn.BETA.DIST(0,0.5,0.5,TRUE,-1,2)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHIDIST` | `CHIDIST(0.1,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(0.1,1)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `CUMIPMT` | `CUMIPMT(0.09,30,125000,1,5,0)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `F.DIST` | `_xlfn.F.DIST(0.5,1,1,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `FV` | `FV(0.05,360,-1000)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,0.5,0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GAMMAINV` | `GAMMAINV(0.001,0.5,0.5)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `GROWTH` | `INDEX(GROWTH({2,4,6},{1,2,3}),1,3)` | 1 | `libm` of Rust against glibc | `matrix_functions_calculate` | 1 |
| `IPMT` | `IPMT(-0.01,2.5,10,-1000)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),1,1)` | 1 | `libm` of Rust against glibc | `matrix_functions_calculate` | 1 |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),2,2)` | 1 | `libm` of Rust against glibc | `matrix_functions_calculate` | 1 |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),3,2)` | 1 | `libm` of Rust against glibc | `matrix_functions_calculate` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(0.5,0,0.5,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-0.1,1,2,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `OPT_PROB_HIT` | `OPT_PROB_HIT(100,0.2,0.05,1,95,105)` | 1 | `libm` of Rust against glibc | `options_calculate` | 1 |
| `POISSON` | `POISSON(10,1,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(0,10,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `PV` | `PV(0.005,360,-1000)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4},{4,5,6},1,3)` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
| `TTEST` | `TTEST({1,2,3,4},{4,5,6},1,3)` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |

## Approved exceptions

Recorded exceptions of up to 25 units of the last place, each a cap on one input equal to its measured difference.
The maintainer approved the families whose results are calculated with `libm` and then add, divide or exponentiate
them (the distributions, the financial functions, and the matrices and regressions `LOGEST` and `GROWTH`); for those
rows the cause is not isolated, which the Cause column says. The probe of the oracle gives values, not the algorithm of
glibc, so a `libm` difference cannot be removed without another implementation of its functions that has the oracle's
bits.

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
- **`IPMT`, `CUMIPMT`.** Recomputed with glibc they come within one unit of the oracle
  (`IPMT(0.05,5,5,1000,0,1)`: oracle `-10.475047534161831`, glibc `-10.475047534161833`, engine `-10.475047534161822`;
  `CUMIPMT(0.09,30,125000,13,24,0)`: oracle `-94054.82032510931`, glibc `-94054.82032510932`, engine
  `-94054.82032510935`). One unit of each is left that `libm` does not explain, and the order of the operations of the
  oracle is not found.

**`IRR`.** The oracle iterates Newton's method on the net present value (each term `flow / (1 + rate)^i`, its derivative
`-i * flow / (1 + rate)^(i + 1)`), adds the terms with its compensated sum (`Sum`), and answers the iterate at which the
step first falls under `1e-7` (the iterates of the measured inputs bound that step between `3.2e-8` and `1.03e-7`, and
`IRR({-100,110},-0.9999999)` stops at a step of `9.99999908e-8`). It is `Err:523` when that does not happen in 20
iterations (`IRR({-100,110},g)` with `g = -1 + 5.1e-5` takes 20 and answers, with `g = -1 + 3.3e-5` takes 21 and is
`Err:523`). `IRR_STEP` and `IRR_ITERATIONS` in `financial.rs` hold both.

| Function | Case | Cap (units of the last place) | Cause | Test |
| --- | --- | --- | --- | --- |
| `IRR` | `IRR({-100,0,0,0,121},-0.5)` | 21 | `libm` `pow` amplified, shown by recalculation with glibc | `financial_functions_calculate` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,-1,0.5,FALSE)` | 21 | approved family, cause not isolated | `distributions_functions_calculate` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,1,0)` | 16 | approved family, cause not isolated | `financial_functions_calculate` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,5,0)` | 16 | approved family, cause not isolated | `financial_functions_calculate` |
| `F.INV` | `_xlfn.F.INV(0.9,5,10)` | 12 | approved family, cause not isolated | `distributions_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),5,2)` | 12 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),5,2)` | 12 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),4,1)` | 11 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),4,1)` | 11 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `SUM(LOGEST(A1:A3,B1:B3,TRUE,TRUE))` | 11 | approved family, cause not isolated | `matrix_functions_calculate` |
| `FV` | `FV(0.05,-3,-1000,-1000,1)` | 10 | approved family, cause not isolated | `financial_functions_calculate` |
| `FV` | `FV(0.05,-3,1000,1000,1)` | 10 | approved family, cause not isolated | `financial_functions_calculate` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,13,24,0)` | 9 | approved family, cause not isolated | `financial_functions_calculate` |
| `IRR` | `IRR({-100,0,0,0,121})` | 8 | `libm` `pow` amplified, shown by recalculation with glibc | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),1,2)` | 8 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,-1,1,FALSE)` | 8 | approved family, cause not isolated | `distributions_functions_calculate` |
| `T.TEST` | `_xlfn.T.TEST({1,"a",3},{4,5,6},1,3)` | 8 | `libm` amplified, shown by recalculation with glibc | `statistical_functions_calculate` |
| `T.TEST` | `_xlfn.T.TEST({1,"a",3},{4,5,6},2,3)` | 8 | `libm` amplified, shown by recalculation with glibc | `statistical_functions_calculate` |
| `TTEST` | `TTEST({1,"a",3},{4,5,6},1,3)` | 8 | `libm` amplified, shown by recalculation with glibc | `statistical_functions_calculate` |
| `TTEST` | `TTEST({1,"a",3},{4,5,6},2,3)` | 8 | `libm` amplified, shown by recalculation with glibc | `statistical_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),3,2)` | 7 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),2,2)` | 7 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),3,2)` | 7 | approved family, cause not isolated | `matrix_functions_calculate` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(0.5,10,5)` | 6 | approved family, cause not isolated | `distributions_functions_calculate` |
| `FDIST` | `FDIST(0.5,10,5)` | 6 | approved family, cause not isolated | `distributions_functions_calculate` |
| `IRR` | `IRR({-100,30,40,50,60},-0.5)` | 6 | `libm` `pow` amplified, shown by recalculation with glibc | `financial_functions_calculate` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,0,0.5,FALSE)` | 6 | approved family, cause not isolated | `distributions_functions_calculate` |
| `PV` | `PV(0.05,-3,-1000)` | 6 | approved family, cause not isolated | `financial_functions_calculate` |
| `PV` | `PV(0.05,-3,1000)` | 6 | approved family, cause not isolated | `financial_functions_calculate` |
| `F.DIST` | `_xlfn.F.DIST(2,5,10,TRUE)` | 5 | approved family, cause not isolated | `distributions_functions_calculate` |
| `FV` | `FV(0.05,-3,-1000)` | 5 | approved family, cause not isolated | `financial_functions_calculate` |
| `FV` | `FV(0.05,-3,1000)` | 5 | approved family, cause not isolated | `financial_functions_calculate` |
| `GROWTH` | `INDEX(GROWTH({3,5,8,9},{1,2,3,4},{5,6}),1,2)` | 5 | approved family, cause not isolated | `matrix_functions_calculate` |
| `IPMT` | `IPMT(0.05,5,5,-1000,0,1)` | 5 | approved family; 1 ULP residual unexplained (order of operations of the oracle not found) | `financial_functions_calculate` |
| `IPMT` | `IPMT(0.05,5,5,1000,0,1)` | 5 | approved family; 1 ULP residual unexplained (order of operations of the oracle not found) | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),2,1)` | 5 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),2,2)` | 5 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),2,1)` | 5 | approved family, cause not isolated | `matrix_functions_calculate` |
| `CUMIPMT` | `CUMIPMT(0.09,30,125000,13,24,0)` | 3 | approved family; 1 ULP residual unexplained (order of operations of the oracle not found) | `financial_functions_calculate` |
| `FV` | `FV(0.05,10,-1000)` | 3 | approved family, cause not isolated | `financial_functions_calculate` |
| `FV` | `FV(0.05,10,1000)` | 3 | approved family, cause not isolated | `financial_functions_calculate` |
| `GROWTH` | `SUM(GROWTH(A1:A3,B1:B3))` | 3 | approved family, cause not isolated | `matrix_functions_calculate` |
| `POISSON` | `POISSON(1,3,TRUE)` | 3 | approved family, cause not isolated | `distributions_functions_calculate` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,3,TRUE)` | 3 | approved family, cause not isolated | `distributions_functions_calculate` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,3,FALSE)` | 3 | approved family, cause not isolated | `distributions_functions_calculate` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,0.5,0.5,FALSE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE,0,1)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `BETADIST` | `BETADIST(0.7,0.5,0.5)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `BETADIST` | `BETADIST(0.7,0.5,0.5,0,1)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `CHIDIST` | `CHIDIST(0.5,2)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `CHIDIST` | `CHIDIST(0.5,2.5)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(0.5,2)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(0.5,2.5)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `CSC` | `_xlfn.CSC(-2.5)` | 2 | `libm` amplified, shown by recalculation with glibc | `mathematical_functions_calculate` |
| `EXPON.DIST` | `_xlfn.EXPON.DIST(1,10,FALSE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `F.DIST` | `_xlfn.F.DIST(5,10,5,TRUE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `FV` | `FV(0.05,10,-1000,-1000,1)` | 2 | approved family, cause not isolated | `financial_functions_calculate` |
| `FV` | `FV(0.05,10,1000,1000,1)` | 2 | approved family, cause not isolated | `financial_functions_calculate` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,2,0.5)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,2,1)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `GAMMAINV` | `GAMMAINV(0.001,2,0.5)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `GAMMAINV` | `GAMMAINV(0.001,2,1)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `GROWTH` | `INDEX(GROWTH(A1:A3,B1:B3),1,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `GROWTH` | `SUM(GROWTH({3,5,8,9},{1,2,3,4},{5,6}))` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `IRR` | `IRR({-1000,300,400,500,100},-0.5)` | 2 | `libm` `pow` amplified, shown by recalculation with glibc | `financial_functions_calculate` |
| `IRR` | `IRR({10,-100,120},-0.5)` | 2 | `libm` `pow` amplified, shown by recalculation with glibc | `financial_functions_calculate` |
| `LOG` | `LOG("3")` | 2 | `libm` amplified, shown by recalculation with glibc | `mathematical_functions_calculate` |
| `LOG` | `LOG("3",10)` | 2 | `libm` amplified, shown by recalculation with glibc | `mathematical_functions_calculate` |
| `LOG` | `LOG(8,"3")` | 2 | `libm` amplified, shown by recalculation with glibc | `mathematical_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),4,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),5,2)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3},{1,2},TRUE,TRUE),1,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3},{1,2},TRUE,TRUE),5,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),4,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),5,2)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},TRUE,TRUE),1,2)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),5,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,1,0.1,TRUE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `NORM.DIST` | `_xlfn.NORM.DIST(-10,1,2,FALSE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `POISSON` | `POISSON(3,3,TRUE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,3,TRUE)` | 2 | approved family, cause not isolated | `distributions_functions_calculate` |
| `PV` | `PV(0.05,10,-1000,-1000,1)` | 2 | approved family, cause not isolated | `financial_functions_calculate` |
| `PV` | `PV(0.05,10,1000,1000,1)` | 2 | approved family, cause not isolated | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),5,1)` | 2 | approved family, cause not isolated | `matrix_functions_calculate` |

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
  `OPT_PROB_HIT(100,0.2,0.05,1,95,105)`, and farther for this input. Hypothesis, not tested: the oracle's normal
  distribution for this function is neither that series nor the `erfc` of glibc.
- **`BESSELK(1e-5,3)`.** The upward recurrence of `modified_second` is the oracle's: seeded with the oracle's own orders
  0 and 1 it gives the oracle's values for the inputs of order 2 and above of `bessel_observations.tsv`. The engine's
  order 1 at `1e-5` is one unit from the oracle's (the branch of `x <= 2`, with `ln` and the series of `I1`), which gives
  this input two units. Cause not isolated.
- **Order of the operations of the oracle in reductions and matrices.** `reduction_bits_random_data` (oracle test of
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
  error of the intercept. What stays open is what has no probe yet: the regressions of several variables and
  those with no intercept (the oracle's Householder decomposition scales each column by its largest entry and
  applies the reflections in an order that the engine does not follow), the inverse of a matrix (`MINVERSE`), the
  series of `BESSELJ`, and `AGGREGATE` over a reference with a rank (`AGGREGATE(8,0,A1:B3,2)` and
  `AGGREGATE(11,0,A1:B3,2)`).

| Function | Case | Cap (units of the last place) | Stage | Test |
| --- | --- | --- | --- | --- |
| `BESSELK` | `BESSELK(1e-5,3)` | 2 | M2 | `bessel_calculate` |
| `OPT_PROB_HIT` | `OPT_PROB_HIT(100,0.2,0.05,1,90,110)` | 2 | M2 | `options_calculate` |
| `LOGEST` | `SUM(LOGEST({3,5,8,9},{1,2,3,4}))` | 1 | M2 | `matrix_functions_calculate` |
| `BESSELJ` | `BESSELJ(0.5,0)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,2)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,3)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,0.5)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,3)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,5)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,10)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,20)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2,10)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2,50)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2.5,2)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2.5,10)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2.5,20)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(10,2)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(10,20)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(20,50)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-1,3)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-1,5)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-1,10)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,0)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,2)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,3)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,0.5)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1e-5,10)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1e-10,5)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1e-10,10)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.1,3)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,1)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,2)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,3)` | 1 | M2 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,1.9)` | 1 | M2 | `bessel_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(8,0,A1:B3,2)` | 1 | M2 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(11,0,A1:B3,2)` | 1 | M2 | `aggregates_rest_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2;3,4}),1,1)` | 1 | M2 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2;3,4}),2,1)` | 1 | M2 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2;3,4}),2,2)` | 1 | M2 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2,3;4,5,6;7,8,10}),3,3)` | 1 | M2 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({TRUE,2;3,4}),1,1)` | 1 | M2 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({TRUE,2;3,4}),2,1)` | 1 | M2 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({TRUE,2;3,4}),2,2)` | 1 | M2 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9}),1,1)` | 1 | M2 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9}),2,1)` | 1 | M2 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),1,1)` | 1 | M2 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),2,1)` | 1 | M2 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2}),1,1)` | 1 | M2 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),3,2)` | 1 | M2 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),4,1)` | 1 | M2 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({1,2,3},{1,1,1},FALSE,TRUE),2,1)` | 1 | M2 | `matrix_functions_calculate` |
