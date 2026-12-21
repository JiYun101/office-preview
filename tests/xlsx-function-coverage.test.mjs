import test from 'node:test';
import assert from 'node:assert/strict';
import { buildXlsx, makeZip } from '../scripts/generate-fixtures.mjs';
import { readZip } from '../src/containers/zip.js';
import { parseOoxml } from '../src/parsers/ooxml.js';

// Each entry targets one distinct function with concrete arguments. Arrays are
// reduced to a scalar so this checks the calculation independently of spill UI.
const cases = [];
function add(group, entries) {
  for (const [formula, expected, target] of entries) {
    const name = target ?? formula.split('(')[0];
    assert.ok(formula.includes(name + '('));
    cases.push({ group, name, formula, expected });
  }
}
const serial = (year, month, day) => (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86400000;
const { PI, exp, sqrt } = Math;
add('math', [
  ['ABS(-4)',4], ['SIGN(-9)',-1], ['INT(-1.2)',-2], ['TRUNC(-1.92,1)',-1.9],
  ['POWER(3,4)',81], ['SQRT(81)',9], ['SQRTPI(4)',sqrt(4*PI)], ['EXP(1)',Math.E],
  ['PI()',PI], ['LN(EXP(1))',1], ['LOG(8,2)',3], ['LOG10(100)',2],
  ['MOD(-7,3)',2], ['QUOTIENT(11,3)',3], ['ROUND(1.25,1)',1.3],
  ['ROUNDUP(-1.21,1)',-1.3], ['ROUNDDOWN(-1.29,1)',-1.2], ['MROUND(7,4)',8],
  ['EVEN(3)',4], ['ODD(4)',5], ['CEILING(2.3,2)',4], ['CEILING.MATH(-2.3,2)',-2],
  ['CEILING.PRECISE(-2.3,2)',-2], ['ISO.CEILING(3.4,2)',4], ['FLOOR(2.5,2)',2],
  ['FLOOR.MATH(-2.5,2)',-4], ['FLOOR.PRECISE(-2.5,2)',-4],
  ['DEGREES(PI()/2)',90], ['RADIANS(90)',PI/2],
  ['SIN(PI()/6)',0.5], ['ASIN(0.5)',PI/6], ['COS(PI()/3)',0.5], ['ACOS(0.5)',PI/3],
  ['TAN(PI()/4)',1], ['ATAN(1)',PI/4], ['ATAN2(1,1)',PI/4], ['ACOT(1)',PI/4],
  ['COT(PI()/4)',1], ['CSC(PI()/6)',2], ['SEC(PI()/3)',2],
  ['SINH(1)',Math.sinh(1)], ['ASINH(1)',Math.asinh(1)], ['COSH(1)',Math.cosh(1)],
  ['ACOSH(2)',Math.acosh(2)], ['TANH(1)',Math.tanh(1)], ['ATANH(0.5)',Math.atanh(.5)],
  ['COTH(1)',1/Math.tanh(1)], ['ACOTH(2)',Math.atanh(.5)], ['CSCH(1)',1/Math.sinh(1)],
  ['SECH(1)',1/Math.cosh(1)], ['FACT(5)',120], ['FACTDOUBLE(7)',105], ['COMBIN(5,2)',10],
  ['COMBINA(3,2)',6], ['MULTINOMIAL(2,3)',10], ['GCD(20,30)',10], ['LCM(3,4)',12],
  ['BASE(15,16,3)','00F'], ['DECIMAL("FF",16)',255], ['ROMAN(42)','XLII'], ['ARABIC("XLII")',42],
  ['SUM(A1:A5)',15], ['PRODUCT(A1:A5)',120], ['SUMSQ(A1:A5)',55], ['SUMIF(C1:C5,"a",A1:A5)',4],
  ['SUMIFS(A1:A5,C1:C5,"b",A1:A5,">2")',4], ['SUMPRODUCT(A1:A5,B1:B5)',110],
  ['SUMX2MY2(B1:B5,A1:A5)',165], ['SUMX2PY2(B1:B5,A1:A5)',275], ['SUMXMY2(B1:B5,A1:A5)',55],
  ['SUBTOTAL(9,B1:B5)',30], ['SERIESSUM(2,0,1,A1:A3)',17],
  ['MDETERM({1,2;3,4})',-2], ['SUM(MMULT({1,2},{3;4}))',11,'MMULT'],
  ['SUM(MUNIT(3))',3,'MUNIT'], ['SUM(MINVERSE({2,0;0,2}))',1,'MINVERSE']
]);
add('logic', [
  ['TRUE()',true], ['FALSE()',false], ['AND(A1=1,A2>0)',true], ['OR(A1=2,A2=2)',true],
  ['NOT(A2=2)',false], ['XOR(TRUE,TRUE,FALSE)',false], ['IF(A2>A1,5,0)',5],
  ['IFERROR(1/0,7)',7], ['IFNA(NA(),8)',8], ['IFS(A1>1,0,A1=1,7)',7],
  ['SWITCH(A1,1,"a",2,"b","x")','a'], ['LET(x,5,x*3)',15], ['LAMBDA(x,x+3)(7)',10],
  ['REDUCE(0,A1:A5,LAMBDA(x,y,x+y))',15],
  ['SUM(BYCOL(A1:B5,LAMBDA(z,SUM(z))))',45,'BYCOL'],
  ['SUM(BYROW(A1:B5,LAMBDA(z,SUM(z))))',45,'BYROW'],
  ['SUM(SCAN(0,A1:A5,LAMBDA(x,y,x+y)))',35,'SCAN'],
  ['SUM(MAP(A1:A5,LAMBDA(z,z*2)))',30,'MAP'],
  ['SUM(MAKEARRAY(2,2,LAMBDA(x,y,x*y)))',9,'MAKEARRAY']
]);
add('info', [
  ['ISBLANK(N1)',true], ['ISERR(1/0)',true], ['ISERROR(NA())',true], ['ISNA(NA())',true],
  ['ISEVEN(4)',true], ['ISODD(5)',true], ['ISFORMULA(M1)',true], ['ISLOGICAL(1=1)',true],
  ['ISNONTEXT(A1)',true], ['ISNUMBER(A1)',true], ['ISREF(A1)',true], ['ISTEXT(C1)',true],
  ['N(TRUE)',1], ['T("abc")','abc'], ['TYPE("3")',2], ['ERROR.TYPE(1/0)',2], ['SHEET()',1],
  ['SHEETS()',2], ['CELL("row",A3)',3], ['FORMULATEXT(M1)','=1+2'], ['IFNA(NA(),"ok")','ok','NA']
]);
add('lookup', [
  ['ADDRESS(2,3,1)','$C$2'], ['AREAS(A1:A5)',1], ['CHOOSE(2,4,5,6)',5],
  ['COLUMN(B1)',2], ['COLUMNS(A1:C5)',3], ['ROW(B3)',3], ['ROWS(A1:C5)',5],
  ['INDEX(A1:B5,3,2)',6], ['INDIRECT("A"&3)',3], ['OFFSET(A1,2,1)',6],
  ['MATCH(3,A1:A5,0)',3], ['XMATCH(6,B1:B5)',3], ['LOOKUP(3,A1:A5,B1:B5)',6],
  ['VLOOKUP(3,A1:B5,2,FALSE)',6], ['HLOOKUP(2,A1:B5,3,FALSE)',6], ['XLOOKUP("c",C1:C5,B1:B5)',10],
  ['SUM(FILTER(A1:A5,C1:C5="a"))',4,'FILTER'], ['ROWS(UNIQUE(C1:C5))',3,'UNIQUE'],
  ['INDEX(SORT(A1:A5,1,-1),1,1)',5,'SORT'], ['INDEX(SORTBY(A1:A5,B1:B5,-1),1,1)',5,'SORTBY'],
  ['SUM(TAKE(A1:A5,2))',3,'TAKE'], ['SUM(DROP(A1:A5,3))',9,'DROP'], ['SUM(SEQUENCE(5))',15,'SEQUENCE'],
  ['SUM(CHOOSECOLS(A1:B5,2))',30,'CHOOSECOLS'], ['SUM(CHOOSEROWS(A1:B5,2))',6,'CHOOSEROWS'],
  ['ROWS(TOCOL(A1:B5))',10,'TOCOL'], ['COLUMNS(TOROW(A1:B5))',10,'TOROW'],
  ['COLUMNS(TRANSPOSE(A1:B5))',5,'TRANSPOSE'], ['COLUMNS(HSTACK(A1:A5,B1:B5))',2,'HSTACK'],
  ['ROWS(VSTACK(A1:A5,B1:B5))',10,'VSTACK'], ['SUM(EXPAND(A1:A2,3,1,5))',8,'EXPAND'],
  ['SUM(WRAPROWS(A1:A5,3,0))',15,'WRAPROWS'], ['SUM(WRAPCOLS(A1:A5,3,0))',15,'WRAPCOLS']
]);
add('text', [
  ['CHAR(65)','A'], ['CODE("ABC")',65], ['UNICHAR(20013)','中'], ['UNICODE("中文")',20013],
  ['CLEAN("a"&CHAR(9)&"b")','ab'], ['CONCAT("a","b")','ab'], ['CONCATENATE("a","b")','ab'],
  ['EXACT("Ab","ab")',false], ['FIND("b","abc")',2], ['FINDB("c","abc")',3],
  ['LEFT("abcd",2)','ab'], ['LEFTB("abcd",2)','ab'], ['RIGHT("abcd",2)','cd'], ['RIGHTB("abcd",2)','cd'],
  ['LEN("abcd")',4], ['LENB("abcd")',4], ['MID("abcd",2,2)','bc'], ['MIDB("abcd",2,2)','bc'],
  ['LOWER("ABC")','abc'], ['UPPER("abc")','ABC'], ['PROPER("abc xyz")','Abc Xyz'],
  ['REPLACE("abc",2,1,"X")','aXc'], ['REPLACEB("abc",2,1,"X")','aXc'], ['REPT("ab",3)','ababab'],
  ['SEARCH("B","abc")',2], ['SEARCHB("C","abc")',3], ['SUBSTITUTE("a-b-c","-","/",2)','a-b/c'],
  ['TEXT(0.125,"0.0%")','12.5%'], ['TEXTAFTER("a/b","/")','b'], ['TEXTBEFORE("a/b","/")','a'],
  ['TEXTJOIN("/",TRUE,C1:C3)','a/b/a'], ['COLUMNS(TEXTSPLIT("a,b,c",","))',3,'TEXTSPLIT'],
  ['TRIM("  a   b  ")','a b'], ['VALUE("123")',123], ['NUMBERVALUE("12,5",",",".")',12.5],
  ['FIXED(1234.5,2,TRUE)','1234.50'], ['ENCODEURL("a b")','a%20b'],
  ['REGEXTEST("abc123","[0-9]+")',true], ['REGEXEXTRACT("abc123","[0-9]+")','123'],
  ['REGEXREPLACE("abc123","[0-9]+","x")','abcx'], ['VALUETOTEXT(123)','123']
]);
add('calendar', [
  ['DATE(2024,2,29)',serial(2024,2,29)], ['DATEDIF(DATE(2020,5,1),DATE(2023,4,30),"Y")',2],
  ['DATEVALUE("1/1/2024")',serial(2024,1,1)], ['DAY(DATE(2024,2,29))',29],
  ['DAYS(DATE(2024,3,1),DATE(2024,2,1))',29], ['DAYS360(DATE(2023,1,1),DATE(2024,1,1))',360],
  ['EDATE(DATE(2024,1,31),1)',serial(2024,2,29)], ['EOMONTH(DATE(2024,2,1),0)',serial(2024,2,29)],
  ['HOUR(TIME(12,34,56))',12], ['MINUTE(TIME(12,34,56))',34], ['SECOND(TIME(12,34,56))',56],
  ['MONTH(DATE(2024,2,29))',2], ['YEAR(DATE(2024,2,29))',2024],
  ['TIME(12,0,0)',.5], ['TIMEVALUE("12:00:00")',.5],
  ['WEEKDAY(DATE(2024,1,1),2)',1], ['WEEKNUM(DATE(2024,1,1),2)',1], ['ISOWEEKNUM(DATE(2024,1,1))',1],
  ['WORKDAY(DATE(2024,1,5),1)',serial(2024,1,8)], ['WORKDAY.INTL(DATE(2024,1,5),1,1)',serial(2024,1,8)],
  ['NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,7))',5], ['NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,7),1)',5],
  ['YEARFRAC(DATE(2023,1,1),DATE(2024,1,1),3)',1]
]);
add('statistics', [
  ['AVEDEV(A1:A5)',1.2], ['AVERAGE(A1:A5)',3], ['AVERAGEA(A1:A5)',3],
  ['AVERAGEIF(C1:C5,"a",B1:B5)',4], ['AVERAGEIFS(A1:A5,C1:C5,"b")',3],
  ['COUNT(A1:A5)',5], ['COUNTA(C1:C5)',5], ['COUNTBLANK(A1:A7)',2],
  ['COUNTIF(A1:A5,">3")',2], ['COUNTIFS(C1:C5,"a",A1:A5,">1")',1],
  ['MAX(A1:A5)',5], ['MAXA(A1:A5)',5], ['MIN(A1:A5)',1], ['MINA(A1:A5)',1],
  ['MAXIFS(A1:A5,C1:C5,"b")',4], ['MINIFS(A1:A5,C1:C5,"b")',2],
  ['MEDIAN(A1:A5)',3], ['MODE.SNGL(D1:D5)',2], ['LARGE(A1:A5,2)',4], ['SMALL(A1:A5,2)',2],
  ['PERCENTILE.INC(A1:A5,0.25)',2], ['PERCENTILE.EXC(A1:A5,0.5)',3],
  ['PERCENTRANK.INC(A1:A5,3)',.5], ['PERCENTRANK.EXC(A1:A5,3)',.5],
  ['QUARTILE.INC(A1:A5,3)',4], ['QUARTILE.EXC(A1:A5,2)',3],
  ['RANK.AVG(2,D1:D5,1)',2.5], ['RANK.EQ(2,D1:D5,1)',2],
  ['TRIMMEAN(A1:A5,0.4)',3], ['STANDARDIZE(8,4,2)',2],
  ['CORREL(A1:A5,B1:B5)',1], ['PEARSON(A1:A5,B1:B5)',1], ['RSQ(A1:A5,B1:B5)',1],
  ['COVARIANCE.P(A1:A5,B1:B5)',4], ['COVARIANCE.S(A1:A5,B1:B5)',5],
  ['SLOPE(B1:B5,A1:A5)',2], ['INTERCEPT(B1:B5,A1:A5)',0], ['STEYX(B1:B5,A1:A5)',0],
  ['FORECAST.LINEAR(6,B1:B5,A1:A5)',12], ['FORECAST(6,B1:B5,A1:A5)',12],
  ['DEVSQ(A1:A5)',10], ['STDEV.P(A1:A5)',sqrt(2)], ['STDEV.S(A1:A5)',sqrt(2.5)],
  ['STDEVA(A1:A5)',sqrt(2.5)], ['STDEVPA(A1:A5)',sqrt(2)], ['VAR.P(A1:A5)',2],
  ['VAR.S(A1:A5)',2.5], ['VARA(A1:A5)',2.5], ['VARPA(A1:A5)',2], ['SKEW(A1:A5)',0], ['SKEW.P(A1:A5)',0],
  ['KURT(A1:A5)',-1.2], ['GEOMEAN(2,8)',4], ['HARMEAN(1,2)',4/3], ['PERMUT(4,2)',12],
  ['PERMUTATIONA(4,2)',16], ['FISHER(0.5)',Math.atanh(.5)], ['FISHERINV(1)',Math.tanh(1)],
  ['NORM.DIST(0,0,1,TRUE)',.5], ['NORM.INV(0.5,3,2)',3], ['NORM.S.DIST(0,TRUE)',.5],
  ['NORM.S.INV(0.5)',0], ['PHI(0)',1/sqrt(2*PI)], ['GAUSS(0)',0],
  ['LOGNORM.DIST(1,0,1,TRUE)',.5], ['LOGNORM.INV(0.5,0,1)',1], ['BETA.DIST(0.5,2,2,TRUE)',.5],
  ['BETA.INV(0.5,2,2)',.5], ['BINOM.DIST(2,4,0.5,FALSE)',6/16], ['BINOM.DIST.RANGE(4,0.5,2,3)',10/16],
  ['BINOM.INV(4,0.5,0.5)',2], ['NEGBINOM.DIST(0,2,0.5,FALSE)',.25], ['POISSON.DIST(0,1,FALSE)',exp(-1)],
  ['HYPGEOM.DIST(1,1,2,4,FALSE)',.5], ['EXPON.DIST(1,1,TRUE)',1-exp(-1)],
  ['WEIBULL.DIST(1,1,1,TRUE)',1-exp(-1)], ['GAMMA(5)',24], ['GAMMA.DIST(1,1,1,TRUE)',1-exp(-1)],
  ['GAMMA.INV(0.5,1,1)',Math.LN2], ['GAMMALN(3)',Math.LN2], ['GAMMALN.PRECISE(3)',Math.LN2],
  ['CHISQ.DIST(2,2,TRUE)',1-exp(-1)], ['CHISQ.DIST.RT(2,2)',exp(-1)],
  ['CHISQ.INV(0.5,2)',2*Math.LN2], ['CHISQ.INV.RT(0.5,2)',2*Math.LN2],
  ['F.DIST(1,4,4,TRUE)',.5], ['F.DIST.RT(1,4,4)',.5], ['F.INV(0.5,4,4)',1], ['F.INV.RT(0.5,4,4)',1],
  ['T.DIST(0,5,TRUE)',.5], ['T.DIST.RT(0,5)',.5], ['T.DIST.2T(0,5)',1],
  ['T.INV(0.5,5)',0], ['T.INV.2T(0.5,1)',1], ['Z.TEST(A1:A5,3,1)',.5]
]);
add('financial', [
  ['FV(0.1,2,0,-100)',121], ['PV(0.1,2,0,-121)',100], ['FVSCHEDULE(100,{0.1,0.1})',121],
  ['PMT(0,4,100)',-25], ['PPMT(0.1,1,1,100)',-100], ['IPMT(0.1,1,1,100)',-10],
  ['NPER(0,-25,100)',4], ['NPV(0.1,110,121)',200], ['RATE(1,0,-100,110)',.1],
  ['IRR(E1:E2)',.1], ['MIRR(E1:E2,0.1,0.1)',.1], ['XIRR(E1:E2,F1:F2)',.1],
  ['XNPV(0.1,E1:E2,F1:F2)',0], ['EFFECT(0.1,2)',.1025], ['NOMINAL(0.1025,2)',.1],
  ['RRI(2,100,121)',.1], ['PDURATION(0.1,100,121)',2], ['SLN(100,10,3)',30],
  ['SYD(100,10,3,1)',45], ['DDB(100,0,5,1)',40], ['DOLLARDE(1.08,16)',1.5],
  ['DOLLARFR(1.5,16)',1.08], ['CUMIPMT(0.1,1,100,1,1,0)',-10],
  ['CUMPRINC(0.1,1,100,1,1,0)',-100]
]);
add('engineering', [
  ['BIN2DEC("1010")',10], ['BIN2HEX("1010")','A'], ['BIN2OCT("1010")','12'],
  ['DEC2BIN(10)','1010'], ['DEC2HEX(10)','A'], ['DEC2OCT(10)','12'],
  ['HEX2DEC("A")',10], ['HEX2BIN("A")','1010'], ['HEX2OCT("A")','12'],
  ['OCT2DEC("12")',10], ['OCT2HEX("12")','A'], ['OCT2BIN("12")','1010'],
  ['BITAND(6,3)',2], ['BITOR(6,3)',7], ['BITXOR(6,3)',5], ['BITLSHIFT(3,2)',12], ['BITRSHIFT(12,2)',3],
  ['DELTA(3,3)',1], ['GESTEP(1,2)',0], ['CONVERT(1,"km","m")',1000],
  ['ERF(0)',0], ['ERF.PRECISE(0)',0], ['ERFC(0)',1], ['ERFC.PRECISE(0)',1],
  ['BESSELJ(0,0)',1], ['BESSELI(0,0)',1],
  ['COMPLEX(3,4)','3+4i'], ['IMABS("3+4i")',5], ['IMAGINARY("3+4i")',4],
  ['IMREAL("3+4i")',3], ['IMARGUMENT("1+i")',PI/4], ['IMCONJUGATE("3+4i")','3-4i'],
  ['IMSUM("1+2i","2+3i")','3+5i'], ['IMSUB("3+4i","1+2i")','2+2i'],
  ['IMPRODUCT("1+i","2")','2+2i'], ['IMDIV("2+4i","2")','1+2i']
]);
add('database', [
  ['DSUM(H1:I6,"amount",K1:K2)',4], ['DCOUNT(H1:I6,"amount",K1:K2)',2],
  ['DCOUNTA(H1:I6,"amount",K1:K2)',2], ['DMAX(H1:I6,"amount",K1:K2)',3],
  ['DMIN(H1:I6,"amount",K1:K2)',1], ['DPRODUCT(H1:I6,"amount",K1:K2)',3],
  ['DAVERAGE(H1:I6,"amount",K1:K2)',2], ['DVAR(H1:I6,"amount",K1:K2)',2],
  ['DVARP(H1:I6,"amount",K1:K2)',1], ['DSTDEV(H1:I6,"amount",K1:K2)',sqrt(2)],
  ['DSTDEVP(H1:I6,"amount",K1:K2)',1], ['DGET(H1:I6,"amount",L1:L2)',5]
]);

const data = {
  A:[1,2,3,4,5], B:[2,4,6,8,10], C:['a','b','a','b','c'], D:[1,2,2,3,5],
  E:[-100,110], F:[serial(2019,1,1),serial(2020,1,1)], H:['cat','a','b','a','b','c'],
  I:['amount',1,2,3,4,5], K:['cat','a'], L:['cat','c']
};
const escape = x => x.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');

test(`XLSX calculates ${cases.length} distinct functions in a workbook without caches`, async () => {
  const parts = await readZip(buildXlsx());
  assert.equal(cases.length, new Set(cases.map(c => c.name)).size, 'duplicate test target');
  const rows = cases.map(({ formula }, i) => {
    const r = i + 1;
    const values = Object.entries(data).filter(([, v]) => i < v.length).map(([col, arr]) => {
      const v = arr[i];
      return typeof v === 'number' ? `<c r="${col}${r}"><v>${v}</v></c>` : `<c r="${col}${r}" t="inlineStr"><is><t>${v}</t></is></c>`;
    }).join('');
    const ref = i === 0 ? '<c r="M1"><f>1+2</f></c>' : '';
    return `<row r="${r}">${values}${ref}<c r="Z${r}"><f>${escape(formula)}</f></c></row>`;
  });
  parts.set('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows.join('')}</sheetData></worksheet>`);
  const model = await parseOoxml(makeZip(Object.fromEntries(parts)), 'xlsx');
  for (const [index, { group, formula, expected }] of cases.entries()) {
    const actual = model.sheets[0].rows[index][25].value;
    const message = `${group} / ${formula} expected ${expected}, received ${actual}`;
    if (typeof expected === 'number') {
      assert.ok(typeof actual === 'number' && Math.abs(actual - expected) <= Math.max(1, Math.abs(expected)) * 1e-8, message);
    } else assert.equal(actual, expected, message);
  }
});
