# Function coverage

Every worksheet function Excel has, whether this package computes it, and the
evidence: captured rows that call the function (a row counts for every function in
its formula), how many match Excel, exactly or within the function's declared
tolerance (in units in the last place, or relative for the iterative functions, the
regression functions `LINEST`, `LOGEST`, `TREND` and `GROWTH`, and the beta, gamma,
chi-squared, F and t distributions), and how many are listed
deviations with their reasons (`QUIRKS.md`, `tests/test_captures.py`,
`tests/test_dynamic_arrays.py`). A random draw counts as listed: it is tested by its
properties, not its value, so a draw that equals Excel's by chance is never counted
as matching. Whether a matching row is exact or within its tolerance depends on the
platform's math library, so the page counts them together and is the same on every
platform.

483 implemented, 18 partial, 22 absent.

Each function's fidelity class:

| class | functions | what it means |
|---|---:|---|
| exact | 308 | every captured row bit for bit |
| last bits | 128 | within the few units in the last place the row states |
| relative tolerance | 44 | within the relative tolerance the row states, and why |
| non-deterministic | 3 | random draws, tested by their properties |
| partial | 18 | the cases the note names are reported, not computed |
| needs an override | 14 | computed only through `Functions.override`: it needs something outside the workbook |
| not implemented | 8 | reported, not computed; `Functions.override` can supply it |

| function | category | status | class | rows | match | listed | tolerance | note |
|---|---|---|---|---:|---:|---:|---|---|
| `ABS` | math | implemented | exact | 20 | 20 | 0 |  |  |
| `ACCRINT` | financial | implemented | exact | 135 | 135 | 0 |  |  |
| `ACCRINTM` | financial | implemented | exact | 34 | 34 | 0 |  |  |
| `ACOS` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `ACOSH` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `ACOT` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `ACOTH` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `ADDRESS` | lookup and reference | implemented | exact | 152 | 152 | 0 |  |  |
| `AGGREGATE` | math | implemented | exact | 666 | 666 | 0 |  |  |
| `AMORDEGRC` | financial | implemented | exact | 71 | 71 | 0 |  |  |
| `AMORLINC` | financial | implemented | exact | 71 | 71 | 0 |  |  |
| `ANCHORARRAY` | lookup and reference | implemented | exact | 0 | 0 | 0 |  |  |
| `AND` | logical | implemented | exact | 29 | 29 | 0 |  |  |
| `ARABIC` | math | implemented | exact | 45 | 45 | 0 |  |  |
| `AREAS` | lookup and reference | implemented | exact | 31 | 31 | 0 |  |  |
| `ARRAYTOTEXT` | text | implemented | exact | 221 | 221 | 0 |  |  |
| `ASC` | | absent | not implemented | | | | |  |
| `ASIN` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `ASINH` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `ATAN` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `ATAN2` | math | implemented | last bits | 200 | 200 | 0 | 4 ulps |  |
| `ATANH` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `AVEDEV` | statistical | implemented | last bits | 36 | 36 | 0 | 4 ulps |  |
| `AVERAGE` | statistical | implemented | exact | 29 | 29 | 0 |  |  |
| `AVERAGEA` | statistical | implemented | exact | 43 | 43 | 0 |  |  |
| `AVERAGEIF` | math | implemented | exact | 92 | 92 | 0 |  |  |
| `AVERAGEIFS` | math | implemented | exact | 102 | 102 | 0 |  |  |
| `BAHTTEXT` | text | implemented | exact | 77 | 77 | 0 |  |  |
| `BASE` | math | implemented | exact | 306 | 306 | 0 |  |  |
| `BESSELI` | engineering | implemented | exact | 1287 | 1287 | 0 |  |  |
| `BESSELJ` | engineering | implemented | last bits | 1366 | 1366 | 0 | 8 ulps |  |
| `BESSELK` | engineering | implemented | exact | 759 | 759 | 0 |  |  |
| `BESSELY` | engineering | implemented | last bits | 963 | 963 | 0 | 8 ulps |  |
| `BETA.DIST` | statistical | implemented | relative tolerance | 695 | 694 | 1 | 1e-13 relative |  |
| `BETA.INV` | statistical | implemented | relative tolerance | 167 | 157 | 10 | 1e-13 relative |  |
| `BETADIST` | statistical | implemented | relative tolerance | 33 | 33 | 0 | 1e-14 relative |  |
| `BETAINV` | statistical | implemented | relative tolerance | 17 | 17 | 0 | 1e-14 relative |  |
| `BIN2DEC` | engineering | implemented | exact | 21 | 21 | 0 |  |  |
| `BIN2HEX` | engineering | implemented | exact | 304 | 304 | 0 |  |  |
| `BIN2OCT` | engineering | implemented | exact | 205 | 205 | 0 |  |  |
| `BINOM.DIST` | statistical | implemented | last bits | 597 | 532 | 65 | 8 ulps |  |
| `BINOM.DIST.RANGE` | statistical | implemented | last bits | 171 | 145 | 26 | 8 ulps |  |
| `BINOM.INV` | statistical | implemented | exact | 182 | 172 | 10 |  |  |
| `BINOMDIST` | statistical | implemented | last bits | 94 | 94 | 0 | 8 ulps |  |
| `BITAND` | engineering | implemented | exact | 201 | 201 | 0 |  |  |
| `BITLSHIFT` | engineering | implemented | exact | 229 | 229 | 0 |  |  |
| `BITOR` | engineering | implemented | exact | 201 | 201 | 0 |  |  |
| `BITRSHIFT` | engineering | implemented | exact | 229 | 229 | 0 |  |  |
| `BITXOR` | engineering | implemented | exact | 201 | 201 | 0 |  |  |
| `BYCOL` | logical | implemented | exact | 9 | 9 | 0 |  |  |
| `BYROW` | logical | implemented | exact | 11 | 11 | 0 |  |  |
| `CALL` | | absent | needs an override | | | | |  |
| `CEILING` | math | implemented | exact | 276 | 276 | 0 |  |  |
| `CEILING.MATH` | math | implemented | exact | 247 | 247 | 0 |  |  |
| `CEILING.PRECISE` | math | implemented | exact | 306 | 306 | 0 |  |  |
| `CELL` | information | partial | partial | 18 | 12 | 6 |  | the formatting kinds where the captures do not decide (a format with a locale tag, a formula's prefix, a width under a Normal font xlformat does not measure) are reported |
| `CHAR` | text | implemented | exact | 1200 | 1200 | 0 |  |  |
| `CHIDIST` | statistical | implemented | relative tolerance | 16 | 16 | 0 | 1e-14 relative |  |
| `CHIINV` | statistical | implemented | relative tolerance | 34 | 30 | 4 | 1e-14 relative |  |
| `CHISQ.DIST` | statistical | implemented | relative tolerance | 198 | 198 | 0 | 1e-12 relative |  |
| `CHISQ.DIST.RT` | statistical | implemented | relative tolerance | 88 | 88 | 0 | 1e-13 relative |  |
| `CHISQ.INV` | statistical | implemented | relative tolerance | 131 | 127 | 4 | 1e-13 relative |  |
| `CHISQ.INV.RT` | statistical | implemented | relative tolerance | 178 | 164 | 14 | 1e-13 relative |  |
| `CHISQ.TEST` | statistical | implemented | relative tolerance | 22 | 22 | 0 | 1e-15 relative |  |
| `CHITEST` | statistical | implemented | relative tolerance | 21 | 21 | 0 | 1e-15 relative |  |
| `CHOOSE` | lookup and reference | implemented | exact | 14 | 14 | 0 |  |  |
| `CHOOSECOLS` | lookup and reference | implemented | exact | 46 | 46 | 0 |  |  |
| `CHOOSEROWS` | lookup and reference | implemented | exact | 32 | 32 | 0 |  |  |
| `CLEAN` | text | implemented | exact | 539 | 539 | 0 |  |  |
| `CODE` | text | implemented | exact | 423 | 423 | 0 |  |  |
| `COLUMN` | lookup and reference | implemented | exact | 10 | 10 | 0 |  |  |
| `COLUMNS` | lookup and reference | implemented | exact | 307 | 307 | 0 |  |  |
| `COMBIN` | math | implemented | last bits | 290 | 290 | 0 | 4 ulps |  |
| `COMBINA` | math | implemented | last bits | 209 | 209 | 0 | 4 ulps |  |
| `COMPLEX` | engineering | implemented | exact | 409 | 409 | 0 |  |  |
| `CONCAT` | text | implemented | exact | 70 | 70 | 0 |  |  |
| `CONCATENATE` | text | implemented | exact | 24 | 24 | 0 |  |  |
| `CONFIDENCE` | statistical | implemented | last bits | 805 | 805 | 0 | 4 ulps |  |
| `CONFIDENCE.NORM` | statistical | implemented | last bits | 806 | 806 | 0 | 4 ulps |  |
| `CONFIDENCE.T` | statistical | implemented | relative tolerance | 99 | 94 | 5 | 1e-14 relative |  |
| `CONVERT` | engineering | implemented | exact | 12232 | 12232 | 0 |  |  |
| `CORREL` | statistical | implemented | last bits | 19 | 19 | 0 | 4 ulps |  |
| `COS` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `COSH` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `COT` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `COTH` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `COUNT` | statistical | implemented | exact | 39 | 39 | 0 |  |  |
| `COUNTA` | statistical | implemented | exact | 32 | 32 | 0 |  |  |
| `COUNTBLANK` | statistical | implemented | exact | 11 | 11 | 0 |  |  |
| `COUNTIF` | math | implemented | exact | 2304 | 2304 | 0 |  |  |
| `COUNTIFS` | math | implemented | exact | 127 | 126 | 0 |  |  |
| `COUPDAYBS` | financial | implemented | exact | 96 | 96 | 0 |  |  |
| `COUPDAYS` | financial | implemented | exact | 110 | 109 | 1 |  |  |
| `COUPDAYSNC` | financial | implemented | exact | 96 | 96 | 0 |  |  |
| `COUPNCD` | financial | implemented | exact | 96 | 96 | 0 |  |  |
| `COUPNUM` | financial | implemented | exact | 110 | 110 | 0 |  |  |
| `COUPPCD` | financial | implemented | exact | 96 | 96 | 0 |  |  |
| `COVAR` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `COVARIANCE.P` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `COVARIANCE.S` | statistical | implemented | last bits | 29 | 29 | 0 | 4 ulps |  |
| `CRITBINOM` | statistical | implemented | exact | 67 | 61 | 6 |  |  |
| `CSC` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `CSCH` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `CUBEKPIMEMBER` | | absent | needs an override | | | | |  |
| `CUBEMEMBER` | | absent | needs an override | | | | |  |
| `CUBEMEMBERPROPERTY` | | absent | needs an override | | | | |  |
| `CUBERANKEDMEMBER` | | absent | needs an override | | | | |  |
| `CUBESET` | | absent | needs an override | | | | |  |
| `CUBESETCOUNT` | | absent | needs an override | | | | |  |
| `CUBEVALUE` | | absent | needs an override | | | | |  |
| `CUMIPMT` | financial | implemented | last bits | 2994 | 2932 | 62 | 8 ulps |  |
| `CUMPRINC` | financial | implemented | last bits | 2994 | 2969 | 25 | 8 ulps |  |
| `DATE` | date and time | implemented | exact | 43 | 43 | 0 |  |  |
| `DATEDIF` | date and time | implemented | exact | 3653 | 3652 | 1 |  |  |
| `DATEVALUE` | date and time | implemented | exact | 1103 | 1100 | 3 |  |  |
| `DAVERAGE` | database | partial | partial | 160 | 160 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DAY` | date and time | implemented | exact | 38 | 38 | 0 |  |  |
| `DAYS` | date and time | implemented | exact | 395 | 395 | 0 |  |  |
| `DAYS360` | date and time | implemented | exact | 402 | 402 | 0 |  |  |
| `DB` | financial | implemented | last bits | 1494 | 1494 | 0 | 8 ulps |  |
| `DBCS` | | absent | not implemented | | | | |  |
| `DCOUNT` | database | partial | partial | 906 | 906 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DCOUNTA` | database | partial | partial | 225 | 225 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DDB` | financial | implemented | last bits | 1197 | 1197 | 0 | 8 ulps |  |
| `DEC2BIN` | engineering | implemented | exact | 313 | 313 | 0 |  |  |
| `DEC2HEX` | engineering | implemented | exact | 313 | 313 | 0 |  |  |
| `DEC2OCT` | engineering | implemented | exact | 313 | 313 | 0 |  |  |
| `DECIMAL` | math | implemented | exact | 89 | 89 | 0 |  |  |
| `DEGREES` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `DELTA` | engineering | implemented | exact | 136 | 136 | 0 |  |  |
| `DEVSQ` | statistical | implemented | last bits | 36 | 36 | 0 | 4 ulps |  |
| `DGET` | database | partial | partial | 225 | 225 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DISC` | financial | implemented | last bits | 381 | 381 | 0 | 4 ulps |  |
| `DMAX` | database | partial | partial | 160 | 160 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DMIN` | database | partial | partial | 160 | 160 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DOLLAR` | text | implemented | exact | 286 | 286 | 0 |  |  |
| `DOLLARDE` | financial | implemented | exact | 225 | 225 | 0 |  |  |
| `DOLLARFR` | financial | implemented | exact | 225 | 225 | 0 |  |  |
| `DPRODUCT` | database | partial | partial | 157 | 157 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DROP` | lookup and reference | implemented | exact | 32 | 32 | 0 |  |  |
| `DSTDEV` | database | partial | partial | 157 | 157 | 0 | 4 ulps | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DSTDEVP` | database | partial | partial | 157 | 157 | 0 | 4 ulps | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DSUM` | database | partial | partial | 230 | 230 | 0 |  | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DURATION` | financial | implemented | last bits | 112 | 111 | 1 | 4 ulps |  |
| `DVAR` | database | partial | partial | 157 | 155 | 2 | 4 ulps | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `DVARP` | database | partial | partial | 157 | 157 | 0 | 4 ulps | a computed criterion the captures do not decide (calling a defined name, in a criteria range on a sheet other than the database's with a relative reference, testing which error a reference outside the records gives) is reported |
| `EDATE` | date and time | implemented | exact | 42 | 42 | 0 |  |  |
| `EFFECT` | financial | implemented | last bits | 148 | 148 | 0 | 4 ulps |  |
| `ENCODEURL` | text | implemented | exact | 179 | 179 | 0 |  |  |
| `EOMONTH` | date and time | implemented | exact | 41 | 41 | 0 |  |  |
| `ERF` | engineering | implemented | last bits | 108 | 103 | 5 | 4 ulps |  |
| `ERF.PRECISE` | engineering | implemented | last bits | 57 | 57 | 0 | 4 ulps |  |
| `ERFC` | engineering | implemented | last bits | 56 | 54 | 2 | 4 ulps |  |
| `ERFC.PRECISE` | engineering | implemented | last bits | 57 | 55 | 2 | 4 ulps |  |
| `ERROR.TYPE` | information | implemented | exact | 813 | 802 | 3 |  |  |
| `EUROCONVERT` | financial | implemented | exact | 5 | 5 | 0 |  |  |
| `EVEN` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `EXACT` | text | implemented | exact | 97 | 97 | 0 |  |  |
| `EXP` | math | implemented | exact | 18 | 18 | 0 |  |  |
| `EXPAND` | lookup and reference | implemented | exact | 41 | 41 | 0 |  |  |
| `EXPON.DIST` | statistical | implemented | last bits | 144 | 144 | 0 | 4 ulps |  |
| `EXPONDIST` | statistical | implemented | last bits | 17 | 17 | 0 | 4 ulps |  |
| `F.DIST` | statistical | implemented | relative tolerance | 546 | 545 | 1 | 1e-12 relative |  |
| `F.DIST.RT` | statistical | implemented | relative tolerance | 254 | 254 | 0 | 1e-12 relative |  |
| `F.INV` | statistical | implemented | relative tolerance | 204 | 200 | 4 | 1e-12 relative |  |
| `F.INV.RT` | statistical | implemented | relative tolerance | 174 | 171 | 3 | 1e-13 relative |  |
| `F.TEST` | statistical | implemented | relative tolerance | 26 | 26 | 0 | 1e-14 relative |  |
| `FACT` | math | implemented | last bits | 37 | 37 | 0 | 8 ulps |  |
| `FACTDOUBLE` | math | implemented | last bits | 37 | 37 | 0 | 8 ulps |  |
| `FALSE` | logical | implemented | exact | 1 | 1 | 0 |  |  |
| `FDIST` | statistical | implemented | relative tolerance | 17 | 17 | 0 | 1e-14 relative |  |
| `FILTER` | lookup and reference | implemented | exact | 46 | 46 | 0 |  |  |
| `FILTERXML` | web | implemented | exact | 258 | 258 | 0 |  |  |
| `FIND` | text | implemented | exact | 52 | 52 | 0 |  |  |
| `FINDB` | text | implemented | exact | 353 | 353 | 0 |  |  |
| `FINV` | statistical | implemented | relative tolerance | 17 | 17 | 0 | 1e-14 relative |  |
| `FISHER` | statistical | implemented | last bits | 19 | 19 | 0 | 4 ulps |  |
| `FISHERINV` | statistical | implemented | last bits | 19 | 19 | 0 | 4 ulps |  |
| `FIXED` | text | implemented | exact | 332 | 332 | 0 |  |  |
| `FLOOR` | math | implemented | exact | 276 | 276 | 0 |  |  |
| `FLOOR.MATH` | math | implemented | exact | 247 | 247 | 0 |  |  |
| `FLOOR.PRECISE` | math | implemented | exact | 306 | 306 | 0 |  |  |
| `FORECAST` | statistical | implemented | last bits | 176 | 175 | 1 | 4 ulps |  |
| `FORECAST.ETS` | | absent | not implemented | | | | | how Excel chooses the smoothing parameters is not known, and every result rests on them; `Functions.override` can supply it |
| `FORECAST.ETS.CONFINT` | | absent | not implemented | | | | | how Excel chooses the smoothing parameters is not known, and every result rests on them; `Functions.override` can supply it |
| `FORECAST.ETS.SEASONALITY` | | absent | not implemented | | | | | how Excel detects a season is not known; `Functions.override` can supply it |
| `FORECAST.ETS.STAT` | | absent | not implemented | | | | | how Excel chooses the smoothing parameters is not known, and every result rests on them; `Functions.override` can supply it |
| `FORECAST.LINEAR` | statistical | implemented | last bits | 176 | 175 | 1 | 4 ulps |  |
| `FORMULATEXT` | information | partial | partial | 130 | 130 | 0 |  | a legacy formula whose @ the captures do not decide (a shape its arguments leave open, a name scoped to a sheet, a LET name taken as a value, a branch of IFS or SWITCH, a table's column of one data row) is reported |
| `FREQUENCY` | statistical | implemented | exact | 54 | 54 | 0 |  |  |
| `FTEST` | statistical | implemented | relative tolerance | 25 | 25 | 0 | 1e-14 relative |  |
| `FV` | financial | implemented | exact | 129 | 129 | 0 |  |  |
| `FVSCHEDULE` | financial | implemented | exact | 89 | 89 | 0 |  |  |
| `GAMMA` | statistical | implemented | last bits | 64 | 62 | 2 | 4 ulps |  |
| `GAMMA.DIST` | statistical | implemented | relative tolerance | 378 | 376 | 2 | 1e-13 relative |  |
| `GAMMA.INV` | statistical | implemented | relative tolerance | 210 | 207 | 3 | 1e-13 relative |  |
| `GAMMADIST` | statistical | implemented | relative tolerance | 22 | 22 | 0 | 1e-14 relative |  |
| `GAMMAINV` | statistical | implemented | relative tolerance | 11 | 11 | 0 | 1e-15 relative |  |
| `GAMMALN` | statistical | implemented | last bits | 63 | 59 | 4 | 4 ulps |  |
| `GAMMALN.PRECISE` | statistical | implemented | last bits | 64 | 60 | 4 | 4 ulps |  |
| `GAUSS` | statistical | implemented | last bits | 20 | 19 | 1 | 4 ulps |  |
| `GCD` | math | implemented | exact | 215 | 215 | 0 |  |  |
| `GEOMEAN` | statistical | implemented | last bits | 36 | 34 | 2 | 4 ulps |  |
| `GESTEP` | engineering | implemented | exact | 136 | 136 | 0 |  |  |
| `GETPIVOTDATA` | lookup and reference | partial | partial | 1 | 1 | 0 |  | read from the pivot table's cells, not computed; what the capture does not decide (a page field showing one item or named, data fields down the rows or beside other fields, a source field two data fields summarize, hidden items, a field given below one not given, a blank cell) is reported; a group of dates is found by its text or by a number; evidence: xlio's capture pivot_read, ten calls, pivot_same_items and pivot_numbers (CAPTURING.md §1) |
| `GROUPBY` | lookup and reference | implemented | exact | 198 | 194 | 4 |  |  |
| `GROWTH` | statistical | implemented | relative tolerance | 27 | 27 | 0 | 5e-14 relative |  |
| `HARMEAN` | statistical | implemented | last bits | 36 | 36 | 0 | 4 ulps |  |
| `HEX2BIN` | engineering | implemented | exact | 311 | 311 | 0 |  |  |
| `HEX2DEC` | engineering | implemented | exact | 28 | 28 | 0 |  |  |
| `HEX2OCT` | engineering | implemented | exact | 212 | 212 | 0 |  |  |
| `HLOOKUP` | lookup and reference | implemented | exact | 215 | 214 | 0 |  |  |
| `HOUR` | date and time | implemented | exact | 27 | 27 | 0 |  |  |
| `HSTACK` | lookup and reference | implemented | exact | 45 | 45 | 0 |  |  |
| `HYPERLINK` | lookup and reference | implemented | exact | 74 | 74 | 0 |  |  |
| `HYPGEOM.DIST` | statistical | implemented | last bits | 634 | 634 | 0 | 8 ulps |  |
| `HYPGEOMDIST` | statistical | implemented | last bits | 70 | 70 | 0 | 8 ulps |  |
| `IF` | logical | implemented | exact | 69 | 69 | 0 |  |  |
| `IFERROR` | logical | implemented | exact | 681 | 672 | 1 |  |  |
| `IFNA` | logical | implemented | exact | 16 | 16 | 0 |  |  |
| `IFS` | logical | implemented | exact | 34 | 34 | 0 |  |  |
| `IMABS` | engineering | implemented | exact | 25 | 25 | 0 |  |  |
| `IMAGE` | | absent | needs an override | | | | |  |
| `IMAGINARY` | engineering | implemented | exact | 51 | 51 | 0 |  |  |
| `IMARGUMENT` | engineering | implemented | last bits | 16 | 16 | 0 | 4 ulps |  |
| `IMCONJUGATE` | engineering | implemented | exact | 16 | 16 | 0 |  |  |
| `IMCOS` | engineering | implemented | exact | 16 | 16 | 0 |  |  |
| `IMCOSH` | engineering | implemented | exact | 17 | 16 | 1 |  |  |
| `IMCOT` | engineering | implemented | exact | 36 | 33 | 3 |  |  |
| `IMCSC` | engineering | implemented | exact | 17 | 15 | 2 |  |  |
| `IMCSCH` | engineering | implemented | exact | 17 | 14 | 3 |  |  |
| `IMDIV` | engineering | implemented | exact | 70 | 70 | 0 |  |  |
| `IMEXP` | engineering | implemented | exact | 16 | 11 | 5 |  |  |
| `IMLN` | engineering | implemented | exact | 35 | 35 | 0 |  |  |
| `IMLOG10` | engineering | implemented | exact | 29 | 26 | 3 |  |  |
| `IMLOG2` | engineering | implemented | exact | 29 | 23 | 6 |  |  |
| `IMPOWER` | engineering | implemented | exact | 186 | 160 | 26 |  |  |
| `IMPRODUCT` | engineering | implemented | exact | 73 | 73 | 0 |  |  |
| `IMREAL` | engineering | implemented | exact | 58 | 58 | 0 |  |  |
| `IMSEC` | engineering | implemented | exact | 17 | 14 | 3 |  |  |
| `IMSECH` | engineering | implemented | exact | 17 | 14 | 3 |  |  |
| `IMSIN` | engineering | implemented | exact | 16 | 14 | 2 |  |  |
| `IMSINH` | engineering | implemented | exact | 17 | 15 | 2 |  |  |
| `IMSQRT` | engineering | implemented | exact | 16 | 10 | 6 |  |  |
| `IMSUB` | engineering | implemented | exact | 70 | 70 | 0 |  |  |
| `IMSUM` | engineering | implemented | exact | 113 | 113 | 0 |  |  |
| `IMTAN` | engineering | implemented | exact | 36 | 34 | 2 |  |  |
| `INDEX` | lookup and reference | implemented | exact | 3614 | 3573 | 28 |  |  |
| `INDIRECT` | lookup and reference | implemented | exact | 63 | 63 | 0 |  |  |
| `INFO` | information | implemented | exact | 24 | 22 | 2 |  |  |
| `INT` | math | implemented | exact | 19 | 18 | 1 |  |  |
| `INTERCEPT` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `INTRATE` | financial | implemented | last bits | 381 | 381 | 0 | 4 ulps |  |
| `IPMT` | financial | implemented | last bits | 92 | 84 | 8 | 4 ulps |  |
| `IRR` | financial | implemented | relative tolerance | 198 | 171 | 27 | 1e-09 relative (iterative: Excel's own stopping tolerance) |  |
| `ISBLANK` | information | implemented | exact | 38 | 38 | 0 |  |  |
| `ISERR` | information | implemented | exact | 25 | 25 | 0 |  |  |
| `ISERROR` | information | implemented | exact | 35 | 34 | 1 |  |  |
| `ISEVEN` | information | implemented | exact | 59 | 59 | 0 |  |  |
| `ISFORMULA` | information | implemented | exact | 27 | 27 | 0 |  |  |
| `ISLOGICAL` | information | implemented | exact | 20 | 20 | 0 |  |  |
| `ISNA` | information | implemented | exact | 28 | 28 | 0 |  |  |
| `ISNONTEXT` | information | implemented | exact | 60 | 60 | 0 |  |  |
| `ISNUMBER` | information | implemented | exact | 125 | 125 | 0 |  |  |
| `ISO.CEILING` | math | implemented | exact | 305 | 305 | 0 |  |  |
| `ISODD` | information | implemented | exact | 59 | 59 | 0 |  |  |
| `ISOMITTED` | information | implemented | exact | 7 | 7 | 0 |  |  |
| `ISOWEEKNUM` | date and time | implemented | exact | 43 | 43 | 0 |  |  |
| `ISPMT` | financial | implemented | last bits | 1326 | 1326 | 0 | 4 ulps |  |
| `ISREF` | information | implemented | exact | 47 | 47 | 0 |  |  |
| `ISTEXT` | information | implemented | exact | 81 | 80 | 1 |  |  |
| `JIS` | | absent | not implemented | | | | |  |
| `KURT` | statistical | implemented | last bits | 36 | 33 | 3 | 4 ulps |  |
| `LAMBDA` | logical | implemented | exact | 106 | 104 | 2 |  |  |
| `LARGE` | statistical | implemented | exact | 37 | 37 | 0 |  |  |
| `LCM` | math | implemented | exact | 215 | 215 | 0 |  |  |
| `LEFT` | text | implemented | exact | 38 | 38 | 0 |  |  |
| `LEFTB` | text | implemented | exact | 92 | 92 | 0 |  |  |
| `LEN` | text | implemented | exact | 624 | 618 | 6 |  |  |
| `LENB` | text | implemented | exact | 30 | 30 | 0 |  |  |
| `LET` | logical | implemented | exact | 63 | 62 | 1 |  |  |
| `LINEST` | statistical | implemented | relative tolerance | 1251 | 1234 | 17 | 4 ulps, 5e-14 relative |  |
| `LN` | math | implemented | exact | 18 | 18 | 0 |  |  |
| `LOG` | math | implemented | last bits | 229 | 229 | 0 | 4 ulps |  |
| `LOG10` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `LOGEST` | statistical | implemented | relative tolerance | 121 | 114 | 7 | 5e-14 relative |  |
| `LOGINV` | statistical | implemented | last bits | 21 | 21 | 0 | 4 ulps |  |
| `LOGNORM.DIST` | statistical | implemented | last bits | 263 | 247 | 16 | 4 ulps |  |
| `LOGNORM.INV` | statistical | implemented | last bits | 168 | 168 | 0 | 4 ulps |  |
| `LOGNORMDIST` | statistical | implemented | last bits | 51 | 50 | 1 | 4 ulps |  |
| `LOOKUP` | lookup and reference | implemented | exact | 138 | 133 | 5 |  |  |
| `LOWER` | text | implemented | exact | 4355 | 4354 | 1 |  |  |
| `MAKEARRAY` | logical | implemented | exact | 14 | 14 | 0 |  |  |
| `MAP` | logical | implemented | exact | 22 | 22 | 0 |  |  |
| `MATCH` | lookup and reference | implemented | exact | 868 | 857 | 11 |  |  |
| `MAX` | statistical | implemented | exact | 29 | 29 | 0 |  |  |
| `MAXA` | statistical | implemented | exact | 43 | 43 | 0 |  |  |
| `MAXIFS` | math | implemented | exact | 105 | 105 | 0 |  |  |
| `MDETERM` | math | implemented | exact | 59 | 59 | 0 |  |  |
| `MDURATION` | financial | implemented | last bits | 115 | 114 | 1 | 4 ulps |  |
| `MEDIAN` | statistical | implemented | exact | 45 | 45 | 0 |  |  |
| `MID` | text | implemented | exact | 114 | 114 | 0 |  |  |
| `MIDB` | text | implemented | exact | 453 | 453 | 0 |  |  |
| `MIN` | statistical | implemented | exact | 23 | 23 | 0 |  |  |
| `MINA` | statistical | implemented | exact | 43 | 43 | 0 |  |  |
| `MINIFS` | math | implemented | exact | 103 | 103 | 0 |  |  |
| `MINUTE` | date and time | implemented | exact | 27 | 27 | 0 |  |  |
| `MINVERSE` | math | implemented | exact | 304 | 304 | 0 |  |  |
| `MIRR` | financial | implemented | last bits | 598 | 598 | 0 | 8 ulps |  |
| `MMULT` | math | implemented | exact | 37 | 37 | 0 |  |  |
| `MOD` | math | implemented | exact | 15 | 15 | 0 |  |  |
| `MODE` | statistical | implemented | exact | 51 | 51 | 0 |  |  |
| `MODE.MULT` | statistical | implemented | exact | 23 | 23 | 0 |  |  |
| `MODE.SNGL` | statistical | implemented | exact | 40 | 40 | 0 |  |  |
| `MONTH` | date and time | implemented | exact | 43 | 43 | 0 |  |  |
| `MROUND` | math | implemented | exact | 276 | 276 | 0 |  |  |
| `MULTINOMIAL` | math | implemented | exact | 47 | 33 | 14 |  |  |
| `MUNIT` | math | implemented | exact | 41 | 41 | 0 |  |  |
| `N` | lookup and reference | implemented | exact | 25 | 25 | 0 |  |  |
| `NA` | information | implemented | exact | 34 | 34 | 0 |  |  |
| `NEGBINOM.DIST` | statistical | implemented | last bits | 397 | 383 | 14 | 8 ulps |  |
| `NEGBINOMDIST` | statistical | implemented | last bits | 32 | 32 | 0 | 8 ulps |  |
| `NETWORKDAYS` | date and time | implemented | exact | 141 | 141 | 0 |  |  |
| `NETWORKDAYS.INTL` | date and time | implemented | exact | 81 | 81 | 0 |  |  |
| `NOMINAL` | financial | implemented | last bits | 148 | 148 | 0 | 4 ulps |  |
| `NORM.DIST` | statistical | implemented | last bits | 23 | 22 | 1 | 4 ulps |  |
| `NORM.INV` | statistical | implemented | last bits | 24 | 24 | 0 | 4 ulps |  |
| `NORM.S.DIST` | statistical | implemented | last bits | 45 | 41 | 4 | 4 ulps |  |
| `NORM.S.INV` | statistical | implemented | last bits | 21 | 21 | 0 | 4 ulps |  |
| `NORMDIST` | statistical | implemented | last bits | 32 | 31 | 1 | 4 ulps |  |
| `NORMINV` | statistical | implemented | last bits | 35 | 35 | 0 | 4 ulps |  |
| `NORMSDIST` | statistical | implemented | last bits | 34 | 29 | 5 | 4 ulps |  |
| `NORMSINV` | statistical | implemented | last bits | 20 | 20 | 0 | 4 ulps |  |
| `NOT` | logical | implemented | exact | 22 | 22 | 0 |  |  |
| `NOW` | date and time | implemented | exact | 1 | 1 | 0 |  |  |
| `NPER` | financial | implemented | exact | 120 | 120 | 0 |  |  |
| `NPV` | financial | implemented | last bits | 89 | 89 | 0 | 4 ulps |  |
| `NUMBERVALUE` | text | implemented | exact | 1239 | 1233 | 6 |  |  |
| `OCT2BIN` | engineering | implemented | exact | 306 | 306 | 0 |  |  |
| `OCT2DEC` | engineering | implemented | exact | 23 | 23 | 0 |  |  |
| `OCT2HEX` | engineering | implemented | exact | 207 | 207 | 0 |  |  |
| `ODD` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `ODDFPRICE` | financial | implemented | last bits | 79 | 79 | 0 | 5 ulps |  |
| `ODDFYIELD` | financial | implemented | relative tolerance | 79 | 79 | 0 | 1e-09 relative (iterative: Excel's own stopping tolerance) |  |
| `ODDLPRICE` | financial | implemented | exact | 75 | 75 | 0 |  |  |
| `ODDLYIELD` | financial | implemented | exact | 75 | 75 | 0 |  |  |
| `OFFSET` | lookup and reference | implemented | exact | 36 | 36 | 0 |  |  |
| `OR` | logical | implemented | exact | 27 | 27 | 0 |  |  |
| `PDURATION` | financial | implemented | last bits | 646 | 646 | 0 | 4 ulps |  |
| `PEARSON` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `PERCENTILE` | statistical | implemented | exact | 57 | 57 | 0 |  |  |
| `PERCENTILE.EXC` | statistical | implemented | exact | 126 | 126 | 0 |  |  |
| `PERCENTILE.INC` | statistical | implemented | exact | 56 | 56 | 0 |  |  |
| `PERCENTOF` | math | implemented | exact | 32 | 32 | 0 |  |  |
| `PERCENTRANK` | statistical | implemented | exact | 182 | 182 | 0 |  |  |
| `PERCENTRANK.EXC` | statistical | implemented | exact | 183 | 183 | 0 |  |  |
| `PERCENTRANK.INC` | statistical | implemented | exact | 183 | 183 | 0 |  |  |
| `PERMUT` | math | implemented | last bits | 290 | 290 | 0 | 4 ulps |  |
| `PERMUTATIONA` | math | implemented | exact | 209 | 209 | 0 |  |  |
| `PHI` | statistical | implemented | last bits | 20 | 20 | 0 | 4 ulps |  |
| `PHONETIC` | | absent | not implemented | | | | |  |
| `PI` | math | implemented | exact | 2 | 2 | 0 |  |  |
| `PIVOTBY` | lookup and reference | implemented | exact | 60 | 57 | 3 |  |  |
| `PMT` | financial | implemented | last bits | 141 | 141 | 0 | 4 ulps |  |
| `POISSON` | statistical | implemented | last bits | 53 | 51 | 2 | 8 ulps |  |
| `POISSON.DIST` | statistical | implemented | last bits | 132 | 118 | 14 | 8 ulps |  |
| `POWER` | math | implemented | exact | 15 | 15 | 0 |  |  |
| `PPMT` | financial | implemented | last bits | 82 | 82 | 0 | 4 ulps |  |
| `PRICE` | financial | implemented | last bits | 123 | 121 | 2 | 8 ulps |  |
| `PRICEDISC` | financial | implemented | last bits | 381 | 381 | 0 | 4 ulps |  |
| `PRICEMAT` | financial | implemented | exact | 55 | 55 | 0 |  |  |
| `PROB` | statistical | implemented | exact | 104 | 104 | 0 |  |  |
| `PRODUCT` | math | implemented | exact | 21 | 21 | 0 |  |  |
| `PROPER` | text | implemented | exact | 8533 | 8533 | 0 |  |  |
| `PV` | financial | implemented | exact | 131 | 131 | 0 |  |  |
| `QUARTILE` | statistical | implemented | exact | 28 | 28 | 0 |  |  |
| `QUARTILE.EXC` | statistical | implemented | exact | 94 | 94 | 0 |  |  |
| `QUARTILE.INC` | statistical | implemented | exact | 27 | 27 | 0 |  |  |
| `QUOTIENT` | math | implemented | exact | 208 | 208 | 0 |  |  |
| `RADIANS` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `RAND` | math | implemented | non-deterministic | 5 | 4 | 1 |  |  |
| `RANDARRAY` | math | implemented | non-deterministic | 34 | 24 | 10 |  |  |
| `RANDBETWEEN` | math | implemented | non-deterministic | 9 | 7 | 2 |  |  |
| `RANK` | statistical | implemented | exact | 25 | 25 | 0 |  |  |
| `RANK.AVG` | statistical | implemented | exact | 23 | 23 | 0 |  |  |
| `RANK.EQ` | statistical | implemented | exact | 23 | 23 | 0 |  |  |
| `RATE` | financial | implemented | relative tolerance | 208 | 202 | 6 | 1e-09 relative (iterative: Excel's own stopping tolerance) |  |
| `RECEIVED` | financial | implemented | last bits | 381 | 381 | 0 | 4 ulps |  |
| `REDUCE` | logical | implemented | exact | 12 | 12 | 0 |  |  |
| `REGEXEXTRACT` | text | partial | partial | 215 | 205 | 10 |  | reported, not computed: a PCRE2 construct re has no faithful rewriting for (\K, \p{...}, \X, branch reset, recursion, a look-behind of varying length, flags inside the pattern), and a search whose estimated worst case passes Excel's match limit |
| `REGEXREPLACE` | text | partial | partial | 64 | 62 | 2 |  | reported, not computed: a PCRE2 construct re has no faithful rewriting for (\K, \p{...}, \X, branch reset, recursion, a look-behind of varying length, flags inside the pattern), and a search whose estimated worst case passes Excel's match limit |
| `REGEXTEST` | text | partial | partial | 186 | 136 | 50 |  | reported, not computed: a PCRE2 construct re has no faithful rewriting for (\K, \p{...}, \X, branch reset, recursion, a look-behind of varying length, flags inside the pattern), and a search whose estimated worst case passes Excel's match limit |
| `REGISTER.ID` | | absent | needs an override | | | | |  |
| `REPLACE` | text | implemented | exact | 130 | 130 | 0 |  |  |
| `REPLACEB` | text | implemented | exact | 1350 | 1350 | 0 |  |  |
| `REPT` | text | implemented | exact | 286 | 234 | 52 |  |  |
| `RIGHT` | text | implemented | exact | 118 | 117 | 1 |  |  |
| `RIGHTB` | text | implemented | exact | 92 | 92 | 0 |  |  |
| `ROMAN` | math | implemented | exact | 168 | 168 | 0 |  |  |
| `ROUND` | math | implemented | exact | 678 | 678 | 0 |  |  |
| `ROUNDDOWN` | math | implemented | exact | 678 | 678 | 0 |  |  |
| `ROUNDUP` | math | implemented | exact | 678 | 678 | 0 |  |  |
| `ROW` | lookup and reference | implemented | exact | 15 | 15 | 0 |  |  |
| `ROWS` | lookup and reference | implemented | exact | 387 | 387 | 0 |  |  |
| `RRI` | financial | implemented | last bits | 646 | 646 | 0 | 4 ulps |  |
| `RSQ` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `RTD` | | absent | needs an override | | | | |  |
| `SCAN` | logical | implemented | exact | 13 | 13 | 0 |  |  |
| `SEARCH` | text | implemented | exact | 649 | 649 | 0 |  |  |
| `SEARCHB` | text | implemented | exact | 535 | 535 | 0 |  |  |
| `SEC` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `SECH` | math | implemented | last bits | 32 | 32 | 0 | 4 ulps |  |
| `SECOND` | date and time | implemented | exact | 27 | 27 | 0 |  |  |
| `SEQUENCE` | math | implemented | exact | 51 | 51 | 0 |  |  |
| `SERIESSUM` | math | implemented | last bits | 70 | 70 | 0 | 4 ulps |  |
| `SHEET` | information | implemented | exact | 29 | 29 | 0 |  |  |
| `SHEETS` | information | implemented | exact | 29 | 29 | 0 |  |  |
| `SIGN` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `SIN` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `SINGLE` | lookup and reference | implemented | exact | 1 | 1 | 0 |  |  |
| `SINH` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `SKEW` | statistical | implemented | last bits | 36 | 36 | 0 | 4 ulps |  |
| `SKEW.P` | statistical | implemented | last bits | 35 | 35 | 0 | 4 ulps |  |
| `SLN` | financial | implemented | exact | 41 | 41 | 0 |  |  |
| `SLOPE` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `SMALL` | statistical | implemented | exact | 36 | 36 | 0 |  |  |
| `SORT` | lookup and reference | implemented | exact | 1743 | 1728 | 2 |  |  |
| `SORTBY` | lookup and reference | implemented | exact | 45 | 45 | 0 |  |  |
| `SQRT` | math | implemented | exact | 18 | 18 | 0 |  |  |
| `SQRTPI` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `STANDARDIZE` | statistical | implemented | exact | 821 | 821 | 0 |  |  |
| `STDEV` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `STDEV.P` | statistical | implemented | last bits | 42 | 42 | 0 | 4 ulps |  |
| `STDEV.S` | statistical | implemented | last bits | 42 | 42 | 0 | 4 ulps |  |
| `STDEVA` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `STDEVP` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `STDEVPA` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `STEYX` | statistical | implemented | last bits | 28 | 28 | 0 | 4 ulps |  |
| `STOCKHISTORY` | | absent | needs an override | | | | |  |
| `SUBSTITUTE` | text | implemented | exact | 523 | 523 | 0 |  |  |
| `SUBTOTAL` | math | implemented | exact | 31 | 31 | 0 |  |  |
| `SUM` | math | implemented | exact | 232 | 232 | 0 |  |  |
| `SUMIF` | math | implemented | exact | 254 | 254 | 0 |  |  |
| `SUMIFS` | math | implemented | exact | 112 | 112 | 0 |  |  |
| `SUMPRODUCT` | math | implemented | exact | 45 | 45 | 0 |  |  |
| `SUMSQ` | statistical | implemented | exact | 41 | 41 | 0 |  |  |
| `SUMX2MY2` | math | implemented | exact | 12 | 12 | 0 |  |  |
| `SUMX2PY2` | math | implemented | exact | 15 | 15 | 0 |  |  |
| `SUMXMY2` | math | implemented | exact | 14 | 14 | 0 |  |  |
| `SWITCH` | logical | implemented | exact | 287 | 287 | 0 |  |  |
| `SYD` | financial | implemented | exact | 261 | 261 | 0 |  |  |
| `T` | text | implemented | exact | 36 | 36 | 0 |  |  |
| `T.DIST` | statistical | implemented | relative tolerance | 234 | 227 | 7 | 1e-12 relative |  |
| `T.DIST.2T` | statistical | implemented | relative tolerance | 104 | 97 | 7 | 1e-13 relative |  |
| `T.DIST.RT` | statistical | implemented | relative tolerance | 108 | 101 | 7 | 1e-13 relative |  |
| `T.INV` | statistical | implemented | relative tolerance | 131 | 114 | 17 | 1e-12 relative |  |
| `T.INV.2T` | statistical | implemented | relative tolerance | 160 | 139 | 21 | 1e-13 relative |  |
| `T.TEST` | statistical | implemented | relative tolerance | 338 | 338 | 0 | 1e-14 relative |  |
| `TAKE` | lookup and reference | implemented | exact | 41 | 41 | 0 |  |  |
| `TAN` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `TANH` | math | implemented | last bits | 31 | 31 | 0 | 4 ulps |  |
| `TBILLEQ` | financial | implemented | last bits | 271 | 270 | 1 | 4 ulps |  |
| `TBILLPRICE` | financial | implemented | last bits | 271 | 271 | 0 | 4 ulps |  |
| `TBILLYIELD` | financial | implemented | last bits | 271 | 271 | 0 | 4 ulps |  |
| `TDIST` | statistical | implemented | relative tolerance | 115 | 115 | 0 | 1e-14 relative |  |
| `TEXT` | text | implemented | exact | 1390 | 1390 | 0 |  |  |
| `TEXTAFTER` | text | implemented | exact | 2631 | 2631 | 0 |  |  |
| `TEXTBEFORE` | text | implemented | exact | 2695 | 2695 | 0 |  |  |
| `TEXTJOIN` | text | implemented | exact | 208 | 208 | 0 |  |  |
| `TEXTSPLIT` | text | implemented | exact | 266 | 266 | 0 |  |  |
| `TIME` | date and time | implemented | exact | 551 | 551 | 0 |  |  |
| `TIMEVALUE` | date and time | implemented | exact | 1173 | 1170 | 3 |  |  |
| `TINV` | statistical | implemented | relative tolerance | 24 | 24 | 0 | 1e-13 relative |  |
| `TOCOL` | lookup and reference | implemented | exact | 66 | 66 | 0 |  |  |
| `TODAY` | date and time | implemented | exact | 3 | 3 | 0 |  |  |
| `TOROW` | lookup and reference | implemented | exact | 48 | 48 | 0 |  |  |
| `TRANSLATE` | | absent | needs an override | | | | |  |
| `TRANSPOSE` | lookup and reference | implemented | exact | 18 | 17 | 0 |  |  |
| `TREND` | statistical | implemented | relative tolerance | 29 | 27 | 2 | 5e-14 relative |  |
| `TRIM` | text | implemented | exact | 24 | 24 | 0 |  |  |
| `TRIMMEAN` | statistical | implemented | last bits | 247 | 247 | 0 | 4 ulps |  |
| `TRIMRANGE` | math | implemented | exact | 149 | 149 | 0 |  |  |
| `TRUE` | logical | implemented | exact | 2 | 2 | 0 |  |  |
| `TRUNC` | math | implemented | exact | 307 | 307 | 0 |  |  |
| `TTEST` | statistical | implemented | relative tolerance | 337 | 337 | 0 | 1e-14 relative |  |
| `TYPE` | information | implemented | exact | 69 | 69 | 0 |  |  |
| `UNICHAR` | text | implemented | exact | 706 | 706 | 0 |  |  |
| `UNICODE` | text | implemented | exact | 287 | 287 | 0 |  |  |
| `UNIQUE` | lookup and reference | implemented | exact | 151 | 151 | 0 |  |  |
| `UPPER` | text | implemented | exact | 4267 | 4267 | 0 |  |  |
| `USDOLLAR` | text | implemented | exact | 222 | 222 | 0 |  |  |
| `VALUE` | text | implemented | exact | 2270 | 2267 | 3 |  |  |
| `VALUETOTEXT` | text | implemented | exact | 218 | 218 | 0 |  |  |
| `VAR` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `VAR.P` | statistical | implemented | last bits | 42 | 42 | 0 | 4 ulps |  |
| `VAR.S` | statistical | implemented | last bits | 42 | 42 | 0 | 4 ulps |  |
| `VARA` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `VARP` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `VARPA` | statistical | implemented | last bits | 41 | 41 | 0 | 4 ulps |  |
| `VDB` | financial | implemented | last bits | 505 | 423 | 82 | 4 ulps |  |
| `VLOOKUP` | lookup and reference | implemented | exact | 394 | 389 | 5 |  |  |
| `VSTACK` | lookup and reference | implemented | exact | 41 | 41 | 0 |  |  |
| `WEBSERVICE` | | absent | needs an override | | | | |  |
| `WEEKDAY` | date and time | implemented | exact | 79 | 79 | 0 |  |  |
| `WEEKNUM` | date and time | implemented | exact | 957 | 877 | 80 |  |  |
| `WEIBULL` | statistical | implemented | last bits | 70 | 70 | 0 | 4 ulps |  |
| `WEIBULL.DIST` | statistical | implemented | last bits | 383 | 371 | 12 | 4 ulps |  |
| `WORKDAY` | date and time | implemented | exact | 153 | 153 | 0 |  |  |
| `WORKDAY.INTL` | date and time | implemented | exact | 81 | 81 | 0 |  |  |
| `WRAPCOLS` | lookup and reference | implemented | exact | 23 | 23 | 0 |  |  |
| `WRAPROWS` | lookup and reference | implemented | exact | 38 | 38 | 0 |  |  |
| `XIRR` | financial | implemented | exact | 709 | 669 | 40 |  |  |
| `XLOOKUP` | lookup and reference | implemented | exact | 554 | 553 | 1 |  |  |
| `XMATCH` | lookup and reference | implemented | exact | 1287 | 1286 | 1 |  |  |
| `XNPV` | financial | implemented | exact | 34 | 34 | 0 |  |  |
| `XOR` | logical | implemented | exact | 131 | 131 | 0 |  |  |
| `YEAR` | date and time | implemented | exact | 41 | 41 | 0 |  |  |
| `YEARFRAC` | date and time | implemented | exact | 995 | 995 | 0 |  |  |
| `YIELD` | financial | implemented | relative tolerance | 124 | 123 | 1 | 1e-09 relative (iterative: Excel's own stopping tolerance) |  |
| `YIELDDISC` | financial | implemented | last bits | 381 | 381 | 0 | 4 ulps |  |
| `YIELDMAT` | financial | implemented | exact | 55 | 55 | 0 |  |  |
| `Z.TEST` | statistical | implemented | relative tolerance | 75 | 75 | 0 | 1e-12 relative |  |
| `ZTEST` | statistical | implemented | relative tolerance | 74 | 74 | 0 | 1e-12 relative |  |
