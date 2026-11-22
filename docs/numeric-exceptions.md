# Numeric exceptions

A number is compared with the oracle's to the bit. The exceptions are the rows of the data file
`crates/sheetrs-testkit/data/numeric_tolerances.tsv`, which this document lists: a function row approves a
difference of up to the units of the last place it says, and an open row is a cap on one input that is a defect
nobody approved. A function row applies to a formula that is a call of that function at its root, seen through
parentheses, a sign and the `INDEX` that picks one item of its result, whose arguments are data or arithmetic over
data with no call in them (`^` the same, over its operands); `A1+B1+EXP(1)`, `EXP(EXP(1))`, `SUM(A1:B2)^2` and a
text that only mentions a function (`"a^b"`) have no tolerance. The test of a row fails when its case differs by more
or by fewer units than the row says, in `sheetrs-formula`, `sheetrs-calc` (`tables_calculate_reading_order`) and
`transcendental_bits_platform_independent`, so a tolerance or a cap is lowered when an improvement allows it.

The functions of the library of mathematics of the platform (`powf`, `exp`, `ln`, `sin`, ...) are called through
`fmath` in `sheetrs-formula`, which delegates to the `libm` crate (pure Rust, MIT, version pinned), so that the engine
gives the same bits on Linux, Windows, macOS and WASM (`transcendental_bits_platform_independent`). The oracle uses
glibc, whose results differ from those of `libm` in the last places. `fmath::powi` is the one function written in
the crate: repeated squaring, which is the order of operations of `KURT` and `SKEW` in the oracle (`libm::pow` there is
2 to 16 units away).

## Policy

Up to one unit of the last place is approved, from 2026-11-21, for the functions that depend on the library of
mathematics, for iterative methods and for other effects of floating point; every other function is exact to the
bit, and more than one unit is an open defect with a stage and a technical reason.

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
| `SKEW` | `SKEW({1,1,2,2,3})` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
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
| `IRR` | `IRR({-100,30,40,50,60},0.5)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),1,1)` | 1 | `libm` of Rust against glibc | `matrix_functions_calculate` | 1 |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(0.5,0,0.5,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `NORM.DIST` | `_xlfn.NORM.DIST(-0.1,1,2,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `OPT_PROB_HIT` | `OPT_PROB_HIT(100,0.2,0.05,1,95,105)` | 1 | `libm` of Rust against glibc | `options_calculate` | 1 |
| `POISSON` | `POISSON(10,1,TRUE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(0,10,FALSE)` | 1 | `libm` of Rust against glibc | `distributions_functions_calculate` | 1 |
| `PV` | `PV(0.005,360,-1000)` | 1 | `libm` of Rust against glibc | `financial_functions_calculate` | 1 |
| `T.TEST` | `_xlfn.T.TEST({1,2,3,4},{4,5,6},1,3)` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |
| `TTEST` | `TTEST({1,2,3,4},{4,5,6},1,3)` | 1 | `libm` of Rust against glibc | `statistical_functions_calculate` | 1 |

## Open defects

Differences of more than one unit of the last place, or of any unit in a function that is not approved, which
nobody approved. `cargo test` does not fail for them: the cap is the difference measured for each case, and the test
fails if it grows or shrinks. Two causes, both closing in M7:

- **`libm` against glibc, amplified.** The result of a function that calls `libm` is up to one unit from glibc's in
  each call, and a formula that adds, subtracts or exponentiates those results (`PV`, `FV`, `CUMPRINC`, the
  distributions, `LOGEST`, `SUM(LOGEST(...))`) carries and amplifies it. The probe of the oracle gives values, not the
  algorithm of glibc (its `exp`, `log` and `pow` come from tables and polynomials that the engine does not have), so
  the difference cannot be removed without another implementation of those functions that has the oracle's bits; one
  in safe Rust would have to reproduce its tables and the order of its operations.
- **Order of the operations of the oracle in reductions and matrices** (`AGGREGATE`, `BESSELJ`, `DEVSQ`, `LINEST`,
  `MINVERSE`, `STDEV.P`, `STDEVP`, `STDEVPA`, `TREND`, `VAR`, `VAR.P`, `VAR.S`, `VARA`, `VARP`, `VARPA`). These functions call no
  function of `fmath`, so the difference is the order in which the oracle adds and multiplies. Seven orders of the
  variance were tried over `DEVSQ(A1:B3,100)` (two passes with the sum and with a compensated sum, sum of squares
  minus the square of the sum over the count, the corrected two-pass form, fused multiply-add, the data reversed, the
  mean times the sum), and none gives the oracle's bits (7999.428571428573); the oracle's source of those functions
  is not read (`docs/clean-room.md`), so the order has to be found by probes of inputs built to tell the orders
  apart, which no probe of the bench does yet. The functions are in the files that evaluate statistics and matrices,
  which the work of M3 leaves as they are.

| Function | Case | Cap (units of the last place) | Stage | Test |
| --- | --- | --- | --- | --- |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,-1,0.5,FALSE)` | 21 | M7 | `distributions_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),5,2)` | 18 | M7 | `matrix_functions_calculate` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,1,0)` | 16 | M7 | `financial_functions_calculate` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,1,5,0)` | 16 | M7 | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),4,1)` | 15 | M7 | `matrix_functions_calculate` |
| `F.INV` | `_xlfn.F.INV(0.9,5,10)` | 12 | M7 | `distributions_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),5,2)` | 12 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),4,1)` | 11 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `SUM(LOGEST(A1:A3,B1:B3,TRUE,TRUE))` | 11 | M7 | `matrix_functions_calculate` |
| `FV` | `FV(0.05,-3,-1000,-1000,1)` | 10 | M7 | `financial_functions_calculate` |
| `FV` | `FV(0.05,-3,1000,1000,1)` | 10 | M7 | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),3,2)` | 10 | M7 | `matrix_functions_calculate` |
| `CUMPRINC` | `CUMPRINC(0.09,30,125000,13,24,0)` | 9 | M7 | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),1,2)` | 8 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),2,2)` | 8 | M7 | `matrix_functions_calculate` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,-1,1,FALSE)` | 8 | M7 | `distributions_functions_calculate` |
| `T.TEST` | `_xlfn.T.TEST({1,"a",3},{4,5,6},1,3)` | 8 | M7 | `statistical_functions_calculate` |
| `T.TEST` | `_xlfn.T.TEST({1,"a",3},{4,5,6},2,3)` | 8 | M7 | `statistical_functions_calculate` |
| `TTEST` | `TTEST({1,"a",3},{4,5,6},1,3)` | 8 | M7 | `statistical_functions_calculate` |
| `TTEST` | `TTEST({1,"a",3},{4,5,6},2,3)` | 8 | M7 | `statistical_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),2,2)` | 7 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),3,2)` | 7 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,2,3},TRUE,TRUE),2,1)` | 7 | M7 | `matrix_functions_calculate` |
| `F.DIST.RT` | `_xlfn.F.DIST.RT(0.5,10,5)` | 6 | M7 | `distributions_functions_calculate` |
| `FDIST` | `FDIST(0.5,10,5)` | 6 | M7 | `distributions_functions_calculate` |
| `LOGNORM.DIST` | `_xlfn.LOGNORM.DIST(3,0,0.5,FALSE)` | 6 | M7 | `distributions_functions_calculate` |
| `PV` | `PV(0.05,-3,-1000)` | 6 | M7 | `financial_functions_calculate` |
| `PV` | `PV(0.05,-3,1000)` | 6 | M7 | `financial_functions_calculate` |
| `F.DIST` | `_xlfn.F.DIST(2,5,10,TRUE)` | 5 | M7 | `distributions_functions_calculate` |
| `FV` | `FV(0.05,-3,-1000)` | 5 | M7 | `financial_functions_calculate` |
| `FV` | `FV(0.05,-3,1000)` | 5 | M7 | `financial_functions_calculate` |
| `GROWTH` | `INDEX(GROWTH({3,5,8,9},{1,2,3,4},{5,6}),1,2)` | 5 | M7 | `matrix_functions_calculate` |
| `IPMT` | `IPMT(0.05,5,5,-1000,0,1)` | 5 | M7 | `financial_functions_calculate` |
| `IPMT` | `IPMT(0.05,5,5,1000,0,1)` | 5 | M7 | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),2,1)` | 5 | M7 | `matrix_functions_calculate` |
| `BESSELK` | `BESSELK(10,10)` | 4 | M7 | `bessel_calculate` |
| `CUMIPMT` | `CUMIPMT(0.09,30,125000,13,24,0)` | 3 | M7 | `financial_functions_calculate` |
| `FV` | `FV(0.05,10,-1000)` | 3 | M7 | `financial_functions_calculate` |
| `FV` | `FV(0.05,10,1000)` | 3 | M7 | `financial_functions_calculate` |
| `GROWTH` | `SUM(GROWTH(A1:A3,B1:B3))` | 3 | M7 | `matrix_functions_calculate` |
| `IRR` | `IRR({-100,30,40,50,60},-0.5)` | 3 | M7 | `financial_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),5,2)` | 3 | M7 | `matrix_functions_calculate` |
| `POISSON` | `POISSON(1,3,TRUE)` | 3 | M7 | `distributions_functions_calculate` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(1,3,TRUE)` | 3 | M7 | `distributions_functions_calculate` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,3,FALSE)` | 3 | M7 | `distributions_functions_calculate` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.5,0.5,0.5,FALSE)` | 2 | M7 | `distributions_functions_calculate` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE)` | 2 | M7 | `distributions_functions_calculate` |
| `BETA.DIST` | `_xlfn.BETA.DIST(0.7,0.5,0.5,TRUE,0,1)` | 2 | M7 | `distributions_functions_calculate` |
| `BETADIST` | `BETADIST(0.7,0.5,0.5)` | 2 | M7 | `distributions_functions_calculate` |
| `BETADIST` | `BETADIST(0.7,0.5,0.5,0,1)` | 2 | M7 | `distributions_functions_calculate` |
| `CHIDIST` | `CHIDIST(0.5,2)` | 2 | M7 | `distributions_functions_calculate` |
| `CHIDIST` | `CHIDIST(0.5,2.5)` | 2 | M7 | `distributions_functions_calculate` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(0.5,2)` | 2 | M7 | `distributions_functions_calculate` |
| `CHISQ.DIST.RT` | `_xlfn.CHISQ.DIST.RT(0.5,2.5)` | 2 | M7 | `distributions_functions_calculate` |
| `CSC` | `_xlfn.CSC(-2.5)` | 2 | M7 | `mathematical_functions_calculate` |
| `EXPON.DIST` | `_xlfn.EXPON.DIST(1,10,FALSE)` | 2 | M7 | `distributions_functions_calculate` |
| `F.DIST` | `_xlfn.F.DIST(5,10,5,TRUE)` | 2 | M7 | `distributions_functions_calculate` |
| `FV` | `FV(0.05,10,-1000,-1000,1)` | 2 | M7 | `financial_functions_calculate` |
| `FV` | `FV(0.05,10,1000,1000,1)` | 2 | M7 | `financial_functions_calculate` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,2,0.5)` | 2 | M7 | `distributions_functions_calculate` |
| `GAMMA.INV` | `_xlfn.GAMMA.INV(0.001,2,1)` | 2 | M7 | `distributions_functions_calculate` |
| `GAMMAINV` | `GAMMAINV(0.001,2,0.5)` | 2 | M7 | `distributions_functions_calculate` |
| `GAMMAINV` | `GAMMAINV(0.001,2,1)` | 2 | M7 | `distributions_functions_calculate` |
| `GROWTH` | `INDEX(GROWTH(A1:A3,B1:B3),1,1)` | 2 | M7 | `matrix_functions_calculate` |
| `GROWTH` | `SUM(GROWTH({3,5,8,9},{1,2,3,4},{5,6}))` | 2 | M7 | `matrix_functions_calculate` |
| `LOG` | `LOG("3")` | 2 | M7 | `mathematical_functions_calculate` |
| `LOG` | `LOG("3",10)` | 2 | M7 | `mathematical_functions_calculate` |
| `LOG` | `LOG(8,"3")` | 2 | M7 | `mathematical_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST(A1:A3,B1:B3,TRUE,TRUE),5,1)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),4,1)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,2,3},{1,1,1},FALSE,TRUE),5,2)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),2,2)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),3,2)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),4,1)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3},{1,2},TRUE,TRUE),1,1)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({1,3},{1,2},TRUE,TRUE),5,1)` | 2 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `INDEX(LOGEST({3;5;8;9},{1,2;3,4;5,6;7,9},TRUE,TRUE),1,2)` | 2 | M7 | `matrix_functions_calculate` |
| `NEGBINOM.DIST` | `_xlfn.NEGBINOM.DIST(2.5,1,0.1,TRUE)` | 2 | M7 | `distributions_functions_calculate` |
| `NORM.DIST` | `_xlfn.NORM.DIST(-10,1,2,FALSE)` | 2 | M7 | `distributions_functions_calculate` |
| `OPT_PROB_HIT` | `OPT_PROB_HIT(100,0.2,0.05,1,90,110)` | 2 | M7 | `options_calculate` |
| `POISSON` | `POISSON(3,3,TRUE)` | 2 | M7 | `distributions_functions_calculate` |
| `POISSON.DIST` | `_xlfn.POISSON.DIST(3,3,TRUE)` | 2 | M7 | `distributions_functions_calculate` |
| `PV` | `PV(0.05,10,-1000,-1000,1)` | 2 | M7 | `financial_functions_calculate` |
| `PV` | `PV(0.05,10,1000,1000,1)` | 2 | M7 | `financial_functions_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(10,0,{1,5,3,9,2},0)` | 1 | M7 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(11,0,A1:B3,2)` | 1 | M7 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(11,0,{1,5,3,9,2},-1)` | 1 | M7 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(11,0,{1,5,3,9,2},0)` | 1 | M7 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(8,0,A1:B3,2)` | 1 | M7 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(8,0,{1,5,3,9,2},-1)` | 1 | M7 | `aggregates_rest_calculate` |
| `AGGREGATE` | `_xlfn.AGGREGATE(8,0,{1,5,3,9,2},0)` | 1 | M7 | `aggregates_rest_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,0)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,0.5)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,2)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-0.5,3)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-1,10)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-1,3)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(-1,5)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.1,3)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,0)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,0.5)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,2)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(0.5,3)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,10)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,20)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,3)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1,5)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(10,2)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(10,20)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1e-10,10)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1e-10,5)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(1e-5,10)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2,10)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2,50)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2.5,10)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2.5,2)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(2.5,20)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(20,50)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,1)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,1.9)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,2)` | 1 | M7 | `bessel_calculate` |
| `BESSELJ` | `BESSELJ(3.7,3)` | 1 | M7 | `bessel_calculate` |
| `DEVSQ` | `DEVSQ(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `LINEST` | `INDEX(LINEST({1,2,3},{1,1,1},FALSE,TRUE),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),4,1)` | 1 | M7 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({1,3,2,5,4},{1,2,3,4,5},TRUE,TRUE),5,1)` | 1 | M7 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({2,4,9},{1,2,3},TRUE,TRUE),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),3,2)` | 1 | M7 | `matrix_functions_calculate` |
| `LINEST` | `INDEX(LINEST({3;5;8;9},{1,2;3,4;5,6;7,9},FALSE,TRUE),4,1)` | 1 | M7 | `matrix_functions_calculate` |
| `LOGEST` | `SUM(LOGEST({3,5,8,9},{1,2,3,4}))` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2,3;4,5,6;7,8,10}),3,3)` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2;3,4}),1,1)` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2;3,4}),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({1,2;3,4}),2,2)` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({TRUE,2;3,4}),1,1)` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({TRUE,2;3,4}),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `MINVERSE` | `INDEX(MINVERSE({TRUE,2;3,4}),2,2)` | 1 | M7 | `matrix_functions_calculate` |
| `STDEV.P` | `_xlfn.STDEV.P(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `STDEVP` | `STDEVP(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `STDEVPA` | `STDEVPA(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9}),1,1)` | 1 | M7 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9}),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),1,1)` | 1 | M7 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2;3,4}),2,1)` | 1 | M7 | `matrix_functions_calculate` |
| `TREND` | `INDEX(TREND({3;5;8;9},{1,2;3,4;5,6;7,9},{1,2}),1,1)` | 1 | M7 | `matrix_functions_calculate` |
| `VAR` | `VAR(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `VAR.P` | `_xlfn.VAR.P(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `VAR.S` | `_xlfn.VAR.S(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `VARA` | `VARA(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `VARP` | `VARP(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
| `VARPA` | `VARPA(A1:B3,100)` | 1 | M7 | `statistical_functions_calculate` |
