"""Independent check of src/engine.js: write formula cases with openpyxl, recalculate them with LibreOffice, dump both to JSON.

    python3 test/fixtures/engine_oracle.py            (needs openpyxl and soffice; writes engine_oracle.json next to this file)
"""
import itertools, json, os, random, subprocess, sys, tempfile
import openpyxl
from openpyxl.worksheet.formula import ArrayFormula

HERE = os.path.dirname(os.path.abspath(__file__))
random.seed(7)

NEW = ('STDEV.S STDEV.P VAR.S VAR.P MODE.SNGL RANK.EQ RANK.AVG PERCENTILE.INC PERCENTILE.EXC QUARTILE.INC QUARTILE.EXC IFS SWITCH XOR IFNA CONCAT TEXTJOIN '
       'MINIFS MAXIFS XLOOKUP XMATCH DAYS CEILING.MATH FLOOR.MATH FORECAST.LINEAR COVARIANCE.P COVARIANCE.S NORM.DIST NORM.S.DIST NORM.INV NORM.S.INV ISOWEEKNUM AGGREGATE UNICHAR UNICODE').split()

def prefix(f):
    """openpyxl writes formulas verbatim, and newer functions need their _xlfn. prefix in the file."""
    out, i, q = '', 0, False
    while i < len(f):
        if f[i] == '"': q = not q
        if not q:
            for n in NEW:
                if f.startswith(n + '(', i) and (i == 0 or not (f[i-1].isalnum() or f[i-1] in '._')):
                    out += '_xlfn.'; break
        out += f[i]; i += 1
    return out

DATA = {  # sheet D: every kind of cell
    'A1': 1, 'A2': 2, 'A3': 3.5, 'A4': -4, 'A5': 5, 'A6': 'text', 'A7': True, 'A8': None, 'A9': '7', 'A10': 0,
    'B1': 10, 'B2': 20, 'B3': 30, 'B4': 20, 'B5': 50, 'B6': 60, 'B7': 70, 'B8': 80, 'B9': 90, 'B10': 100,
    'C1': 'apple', 'C2': 'Banana', 'C3': 'cherry', 'C4': 'apple pie', 'C5': 'banana', 'C6': 'fig', 'C7': '', 'C8': None, 'C9': 'a*b', 'C10': 'Grape',
    'D1': 1, 'D2': 3, 'D3': 5, 'D4': 7, 'D5': 9, 'D6': 11, 'D7': 13, 'D8': 15, 'D9': 17, 'D10': 19,
    'E1': '=1/0', 'E2': '=NA()', 'E3': 4, 'E4': '=D1/0+1', 'E5': 6,
    'F1': 44197, 'F2': 44228.5, 'F3': 44255, 'F4': 44256, 'F5': 60, 'F6': 45350, 'F7': 1, 'F8': 45351.75,
    'G1': 'x', 'G2': 'y', 'G3': 'x', 'G4': 'z', 'G5': 'x', 'G6': 'y', 'G7': 'x', 'G8': 'X', 'G9': 'y', 'G10': None,
    'H1': -1000, 'H2': 300, 'H3': 420, 'H4': 680, 'H5': 50,
    'I1': 'id', 'J1': 'q1', 'K1': 'q2', 'L1': 'q3', 'I2': 'r1', 'J2': 11, 'K2': 12, 'L2': 13, 'I3': 'r2', 'J3': 21, 'K3': 22, 'L3': 23, 'I4': 'r3', 'J4': 31, 'K4': 32, 'L4': 33,
    'M1': '=SUBTOTAL(9,B1:B3)', 'M2': 5, 'M3': 6, 'M4': '=SUBTOTAL(9,M2:M3)', 'M5': '=SUBTOTAL(9,M1:M4)',
}
C, ARR = [], []
add = lambda *f: C.extend(f)

# operators over every pair of operand kinds
ops = ['3', '-0.5', '"5"', '"abc"', '""', 'TRUE', 'D!A8', 'D!A6', 'D!A9', 'D!A7', 'D!E1', '"12%"']
for a, b in itertools.product(ops, ops):
    for op in ['+', '-', '*', '/', '&', '=', '<', '>=']: add(f'{a}{op}{b}')
for a in ops: add(f'-{a}', f'+{a}', f'{a}%', f'{a}^2', f'2^{a}', f'--{a}', f'N({a})', f'T({a})', f'IF({a},1,2)', f'ISBLANK({a})', f'ISNUMBER({a})', f'ISTEXT({a})', f'ISERROR({a})', f'ISNA({a})', f'ISERR({a})', f'ISLOGICAL({a})', f'LEN({a})', f'SUM({a},1)', f'COUNT({a},1)', f'COUNTA({a},1)', f'AND({a},TRUE)', f'OR({a},FALSE)', f'NOT({a})', f'IFERROR({a},"e")', f'MAX({a},1)', f'AVERAGE({a},1)', f'ABS({a})', f'VALUE({a})')
add('2^3^2', '-2^2', '2^-1', '0^0', '0^-1', '(-8)^(1/3)', '10%%', '5%*200', '1-1.1+0.1', '0.1+0.2-0.3', '1.1-1-0.1', '(0.1+0.2)=0.3', '43.1-43.2+1', '1/3&""', '1E20&""', '1E21&""', '123456789012&""', '0.0001&""', '0.00001&""', '0.1+0.2&""', '1E-10&""', '-0&""', '"a"&1+1', '1=1=TRUE', '"a"<"B"', '"a"="A"', '"b">"A"', '1<"a"', '"a"<TRUE', '"Z"<FALSE', '"a-b"<"ab"', '"_a"<"a"', '" "<"a"', '"é"<"f"', '1E308*10', '2^2000', '-1^0.5', '10^-400', '1E15+0.5', '123456789*987654321')

nums = ['0', '1', '-1', '2.5', '-2.5', '1234.5678', '-1234.5678', '0.5', '1.005', '2.675', '-0.05', '1E10', '0.1+0.7', '1.15', '33.333333333']
for v in nums:
    for d in ['-2', '-1', '0', '1', '2', '3.7']: add(f'ROUND({v},{d})', f'ROUNDUP({v},{d})', f'ROUNDDOWN({v},{d})', f'TRUNC({v},{d})')
    add(f'INT({v})', f'SIGN({v})', f'EVEN({v})', f'ODD({v})', f'EXP({v}/100)', f'LN({v})', f'LOG10({v})', f'LOG({v},2)', f'SQRT({v})', f'SIN({v})', f'COS({v})', f'TAN({v})', f'ATAN({v})', f'ASIN({v}/2000)', f'ACOS({v}/2000)', f'SINH({v}/1000)', f'DEGREES({v})', f'RADIANS({v})')
    for s in ['1', '0.5', '3', '-2', '0.1']: add(f'MOD({v},{s})', f'CEILING({v},{s})', f'FLOOR({v},{s})', f'MROUND({v},{s})', f'QUOTIENT({v},{s})', f'CEILING.MATH({v},{s})', f'FLOOR.MATH({v},{s})')
add('MOD(5,0)', 'INT(4.1*100)', 'INT((0.1+0.7)*10)', 'ROUND(4.1*100,0)', 'FACT(5)', 'FACT(-1)', 'COMBIN(10,3)', 'COMBIN(3,10)', 'PERMUT(5,2)', 'GCD(12,18)', 'LCM(4,6)', 'PI()', 'ATAN2(1,2)', 'ATAN2(0,0)', 'POWER(2,0.5)', 'POWER(0,0)', 'LOG(100)', 'LOG(8,2)', 'LOG(0)', 'ROUND("2.5",0)', 'ROUND(D!A6,1)', 'MOD(-7,3)', 'MOD(7,-3)', 'MOD(1,0.1)', 'SUMSQ(3,4)')

rngs = ['D!A1:A10', 'D!A1:A5', 'D!B1:B10', 'D!D1:D10', 'D!A1:B10', 'D!C1:C10', 'D!E1:E5', 'D!A8', 'D!A6:A8', 'D!Z1:Z9', 'D!H1:H5']
for r in rngs:
    for f in 'SUM AVERAGE AVERAGEA COUNT COUNTA COUNTBLANK MIN MAX MINA MAXA MEDIAN MODE STDEV STDEV.S STDEVP STDEV.P VAR VAR.S VARP VAR.P PRODUCT SUMSQ DEVSQ AVEDEV GEOMEAN HARMEAN SUMPRODUCT AND OR XOR'.split(): add(f'{f}({r})')
    for k in ['1', '2', '3', '0', '20']: add(f'LARGE({r},{k})', f'SMALL({r},{k})')
    for p in ['0', '0.25', '0.5', '0.9', '1', '1.5']: add(f'PERCENTILE({r},{p})', f'PERCENTILE.EXC({r},{p})')
    for q in ['0', '1', '2', '3', '4', '5']: add(f'QUARTILE({r},{q})')
    for n in list(range(1, 12)) + [101, 102, 103, 109, 111]: add(f'SUBTOTAL({n},{r})')
    for v in ['5', '20', '1']: add(f'RANK({v},{r})', f'RANK({v},{r},1)', f'RANK.AVG({v},{r})')
add('SUM(1,"2",TRUE)', 'SUM(1,"x")', 'SUM({1,2,"3",TRUE})', 'SUM(D!A1:A3,D!B1:B2,5)', 'SUM((D!A1:A3,D!B1:B2))', 'SUM(D!A:A)', 'SUM(D!1:1)', 'SUM(D!A1:B3 D!B1:C2)', 'SUM(D!A1:A2 D!B1:B2)', 'COUNT(1,"2","x",TRUE,)', 'COUNTA("",1)', 'MAX("5",3)', 'MIN(D!C1:C5)', 'AVERAGE(D!C1:C5)', 'SUM()', 'SUBTOTAL(9,D!M1:M5)', 'SUBTOTAL(9,D!M1:M4)', 'SUBTOTAL(2,D!M1:M4)', 'D!M5', 'SUBTOTAL(12,D!B1:B3)', 'AGGREGATE(9,6,D!E1:E5)', 'AGGREGATE(1,6,D!E1:E5)', 'AGGREGATE(9,4,D!B1:B5)', 'AGGREGATE(14,6,D!E1:E5,1)', 'AGGREGATE(4,6,D!E1:E5)', 'AGGREGATE(9,4,D!E1:E5)', 'AGGREGATE(12,6,D!B1:B9)', 'AGGREGATE(16,6,D!B1:B9,0.3)')

crit = ['5', '"5"', '"x"', '"X"', '">5"', '">=20"', '"<20"', '"<>20"', '"=20"', '"<>x"', '"a*"', '"*an*"', '"?ig"', '"a~*b"', '""', '"="', '"<>"', '"<>a*"', 'TRUE', '"TRUE"', '">b"', '"<=banana"', 'D!B2', 'D!A8', '"7"', '7', '">"&D!A1', '"#N/A"', '"#DIV/0!"', '0', '"0"', '"apple"', '"*"', '"<>5"', '"=x"', '" x"']
for c in crit:
    for r in ['D!A1:A10', 'D!B1:B10', 'D!C1:C10', 'D!G1:G10', 'D!E1:E5']: add(f'COUNTIF({r},{c})')
    for r in ['D!A1:A10', 'D!B1:B10', 'D!C1:C10', 'D!G1:G10']: add(f'SUMIF({r},{c},D!D1:D10)', f'AVERAGEIF({r},{c},D!B1:B10)', f'SUMIFS(D!D1:D10,{r},{c},D!B1:B10,">20")', f'COUNTIFS({r},{c},D!D1:D10,"<15")', f'MAXIFS(D!D1:D10,{r},{c})', f'MINIFS(D!D1:D10,{r},{c})', f'AVERAGEIFS(D!D1:D10,{r},{c})')
add('SUMIF(D!B1:B10,">20")', 'SUMIF(D!G1:G10,"x",D!D1)', 'SUMIF(D!G1:G10,"x",D!D3:D4)', 'SUMIF(D!A:A,5,D!B:B)', 'COUNTIF(D!G:G,"x")', 'SUMIFS(D!D1:D9,D!G1:G10,"x")', 'COUNTIF(D!F1:F8,"2021-01-01")', 'COUNTIF(D!F1:F8,">=1/1/2021")', 'SUMPRODUCT((D!G1:G10="x")*D!B1:B10)', 'SUMPRODUCT(--(D!G1:G10="x"),D!B1:B10)', 'SUMPRODUCT((D!B1:B10>20)*(D!G1:G10="y"))', 'SUMPRODUCT(D!A1:A5,D!B1:B5)', 'SUMPRODUCT(D!A1:A10,D!B1:B10)', 'SUMPRODUCT(D!A1:A5,D!B1:B4)', 'SUMPRODUCT(D!A1:A5*D!B1:B5)', 'SUMPRODUCT(D!A1:A6*D!B1:B6)', 'SUMPRODUCT(LEN(D!C1:C10))', 'SUMPRODUCT(1/COUNTIF(D!G1:G9,D!G1:G9))', 'SUMPRODUCT(MAX((D!G1:G10="x")*D!B1:B10))', 'SUMPRODUCT(ROUND(D!A1:A5/3,1))', 'SUMPRODUCT(D!J2:L4*(D!I2:I4="r2")*(D!J1:L1="q2"))', 'SUMPRODUCT(D!J2:L4*(D!I2:I4="r2"))', 'SUM(SUMIF(D!G1:G10,{"x","y"},D!B1:B10))', 'SUMPRODUCT(SUMIF(D!G1:G10,D!G1:G4,D!B1:B10))', 'SUM(LARGE(D!B1:B10,{1,2,3}))', 'SUMPRODUCT(--(MONTH(D!F1:F4)=2))')

for k in ['5', '6', '3', '0', '20', '1', '"x"', '"5"', 'D!A8', '19']:
    add(f'VLOOKUP({k},D!D1:E10,1)', f'VLOOKUP({k},D!D1:E10,1,FALSE)', f'VLOOKUP({k},D!D1:E10,2,0)', f'MATCH({k},D!D1:D10)', f'MATCH({k},D!D1:D10,0)', f'MATCH({k},D!D1:D10,1)', f'MATCH({k},{{20,15,10,5,1}},-1)', f'LOOKUP({k},D!D1:D10,D!B1:B10)', f'LOOKUP({k},D!D1:E10)', f'XLOOKUP({k},D!D1:D10,D!B1:B10)', f'XLOOKUP({k},D!D1:D10,D!B1:B10,"none")', f'XLOOKUP({k},D!D1:D10,D!B1:B10,"none",-1)', f'XLOOKUP({k},D!D1:D10,D!B1:B10,"none",1)', f'XMATCH({k},D!D1:D10)', f'MATCH({k},D!A1:A10,0)', f'MATCH({k},D!A1:A10,1)')
for k in ['"apple"', '"APPLE"', '"ban*"', '"?ig"', '"a~*b"', '"zzz"', '"b"', '"grape"', '""']:
    add(f'MATCH({k},D!C1:C10,0)', f'VLOOKUP({k},D!C1:D10,2,FALSE)', f'XLOOKUP({k},D!C1:C10,D!D1:D10)', f'XLOOKUP({k},D!C1:C10,D!D1:D10,,2)', f'MATCH({k},{{"a","c","e","g"}})', f'SEARCH({k},"Sweet APPLE and fig a*b")', f'FIND({k},"apple and fig")')
add('VLOOKUP("r2",D!I1:L4,3,FALSE)', 'VLOOKUP("r2",D!I1:L4,5,FALSE)', 'VLOOKUP("r2",D!I1:L4,0,FALSE)', 'HLOOKUP("q2",D!I1:L4,3,FALSE)', 'HLOOKUP("q9",D!I1:L4,3,FALSE)', 'HLOOKUP("q2",D!I1:L4,9,FALSE)', 'INDEX(D!I1:L4,2,3)', 'INDEX(D!I1:L4,MATCH("r3",D!I1:I4,0),MATCH("q1",D!I1:L1,0))', 'INDEX(D!B1:B10,3)', 'INDEX(D!I1:L1,3)', 'INDEX(D!I1:L4,9,1)', 'INDEX(D!I1:L4,-1,1)', 'SUM(INDEX(D!J2:L4,0,2))', 'SUM(INDEX(D!J2:L4,2,0))', 'SUM(D!B1:INDEX(D!B1:B10,3))', 'INDEX({1,2;3,4},2,1)', 'INDEX((D!A1:A3,D!B1:B3),2,1,2)', 'LOOKUP(2,1/(D!G1:G9="y"),D!B1:B9)', 'MATCH(1,INDEX((D!G1:G9="y")*(D!B1:B9>20),0),0)', 'VLOOKUP("y",CHOOSE({1,2},D!G1:G9,D!B1:B9),2,FALSE)', 'SUM(OFFSET(D!B1,1,0,3,1))', 'OFFSET(D!B1,2,0)', 'OFFSET(D!B1,-1,0)', 'SUM(OFFSET(D!B5,0,0,-3))', 'SUM(D!B1:OFFSET(D!B1,2,0))', 'INDIRECT("D!B2")', 'SUM(INDIRECT("D!B1:B"&3))', 'INDIRECT("nope")', 'INDIRECT("D!$B$2",TRUE)', 'ROW(D!B7)', 'COLUMN(D!C7)', 'ROWS(D!B2:C9)', 'COLUMNS(D!B2:E9)', 'ROWS({1;2;3})', 'ROW()', 'COLUMN()', 'SUMPRODUCT(ROW(D!A1:A5))', 'ADDRESS(3,4)', 'ADDRESS(3,4,2)', 'ADDRESS(3,4,3)', 'ADDRESS(3,4,4)', 'ADDRESS(3,30,1,TRUE,"D")', 'ADDRESS(3,4,1,TRUE,"My Sheet")', 'CHOOSE(2,"a","b","c")', 'CHOOSE(4,"a","b")', 'CHOOSE(2.9,1,2,3)', 'SUM(CHOOSE(2,D!A1:A3,D!B1:B3))', 'AREAS((D!A1:A2,D!B1))')

add('IF(TRUE,1)', 'IF(FALSE,1)', 'IF("TRUE",1,2)', 'IF("x",1,2)', 'IF(1,,2)', 'IF(TRUE,D!A8)', 'IF(D!A8="",1,2)', 'IF(D!A8=0,1,2)', 'IFS(FALSE,1,TRUE,2)', 'IFS(FALSE,1)', 'IFS(1/0,1,TRUE,2)', 'SWITCH(2,1,"a",2,"b")', 'SWITCH(3,1,"a",2,"b","c")', 'SWITCH(3,1,"a")', 'SWITCH("A","a",1,2)', 'IFNA(NA(),1)', 'IFNA(1/0,1)', 'IFERROR(1/0,1)', 'IFERROR(D!A8,1)', 'AND()', 'AND(D!A1:A5)', 'AND(D!C1:C3)', 'OR(D!A10,D!A8)', 'XOR(TRUE,TRUE,TRUE)', 'NOT(0)', 'TRUE()', 'NA()', 'ERROR.TYPE(1/0)', 'ERROR.TYPE(NA())', 'ERROR.TYPE(1)', 'TYPE(1)', 'TYPE("a")', 'TYPE(TRUE)', 'ISREF(D!A1)', 'ISEVEN(4)', 'ISODD(-3)', 'ISNONTEXT(1)', 'IF({1,0},5,6)', 'nosuchname', 'IF(1/0,1,2)', 'AND(TRUE,1/0)', 'OR(TRUE,1/0)')

for s in ['"Hello World"', '"  a  b  "', '"o\'neil mc-donald 2nd"', '1234.5', 'TRUE', 'D!A8', '""']:
    add(f'LEFT({s},3)', f'LEFT({s})', f'RIGHT({s},3)', f'RIGHT({s},0)', f'MID({s},2,3)', f'MID({s},0,3)', f'MID({s},50,3)', f'TRIM({s})', f'UPPER({s})', f'LOWER({s})', f'PROPER({s})', f'REPT({s},2)', f'SUBSTITUTE({s},"l","L")', f'SUBSTITUTE({s},"l","L",2)', f'REPLACE({s},2,3,"#")', f'EXACT({s},"Hello World")', f'CONCATENATE({s},1,TRUE)', f'CONCAT({s},D!C1:C3)', f'CODE({s})', f'CLEAN({s})', f'FIND("o",{s})', f'FIND("o",{s},6)', f'SEARCH("O",{s})')
add('LEFT("abc",-1)', 'FIND("","abc")', 'FIND("z","abc")', 'FIND("a","abc",0)', 'SEARCH("b?","abc")', 'SEARCH("~*","a*b")', 'SEARCH("","abc",2)', 'TEXTJOIN(",",TRUE,D!C1:C10)', 'TEXTJOIN(",",FALSE,D!C1:C10)', 'TEXTJOIN("-",TRUE,1,"a",TRUE)', 'CHAR(65)', 'CHAR(0)', 'CHAR(128)', 'CODE("A")', 'UNICHAR(8364)', 'UNICODE("€")', 'REPT("ab",-1)', 'REPT("ab",2.9)', 'FIXED(1234.567,1)', 'FIXED(1234.567,1,TRUE)', 'FIXED(1234.567,-2)', 'DOLLAR(-1234.567)', 'DOLLAR(12.5,1)', 'SUBSTITUTE("aaa","a","b",2)', 'SUBSTITUTE("abc","","x")')
for t in ['"12"', '" 12 "', '"1,234.5"', '"$1,234.50"', '"12%"', '"-5"', '"(5)"', '"1e3"', '"1/2/2020"', '"2020-01-02"', '"2-Jan-2020"', '"Jan 2, 2020"', '"12:30"', '"1:30 PM"', '"2020-01-02 06:00"', '"abc"', '"1 2"', '"TRUE"', '"5-"', '"1,23"', '"."', '"1.5.2"', '"30/2/2020"', '"Jan 2020"']: add(f'VALUE({t})', f'{t}+0', f'DATEVALUE({t})', f'ISNUMBER({t}*1)')
add('TIMEVALUE("12:30")', 'TIMEVALUE("1:30:15 PM")', 'TIMEVALUE("x")')

fmts = ['General', '0', '0.00', '#,##0', '#,##0.00', '0%', '0.0%', '0.00E+00', '$#,##0.00', '#,##0;(#,##0)', '#,##0.00;[Red]-#,##0.00;"zero"', '000', '00000.0', '#.##', '0.0#', '#,##0,', '0.0,,"M"', '"Total: "0', '0 "kg"', '# ?/?', '# ??/??', '+0;-0;0', '#', '0.0_)', '@']
for f in fmts:
    q = f.replace('"', '""')
    for v in ['0', '1234.567', '-1234.567', '0.256', '1234567.891', '-0.004', '12', '"abc"']: add(f'TEXT({v},"{q}")')
for f in ['yyyy-mm-dd', 'm/d/yyyy', 'dd/mm/yy', 'mmm d, yyyy', 'mmmm yyyy', 'ddd', 'dddd', 'd-mmm-yy', 'h:mm', 'hh:mm:ss', 'h:mm AM/PM', 'yyyy-mm-dd hh:mm', '[h]:mm', 'mm:ss', 'mmm', 'yy', 'd', 'mmmmm', 'dd.mm.yyyy', 'm', 'hh', '[mm]:ss']:
    for v in ['44197', '44228.52345', 'D!F5', '45351.75', '1.999']: add(f'TEXT({v},"{f}")')
add('TEXT("44197","yyyy")', 'TEXT(TRUE,"0")', 'TEXT(1/0,"0")', 'TEXT(5,"")', 'TEXT("1/2/2020","mmm")', 'TEXT(1234.5,"000-0000")', 'TEXT(5551234567,"(000) 000-0000")', 'TEXT(0.5,"h:mm:ss")', 'TEXT(-1,"yyyy")')

ds = ['44197', '44228.5', '44255', '44620', '45351', '1', '60', '61', '59', '45657', 'D!A8', '"2024-02-29"', '-1', '40238', '36526']
for d in ds:
    add(*[f'{f}({d})' for f in 'YEAR MONTH DAY HOUR MINUTE SECOND WEEKDAY WEEKNUM ISOWEEKNUM'.split()])
    for n in ['0', '1', '-1', '13', '-14', '1.9']: add(f'EDATE({d},{n})', f'EOMONTH({d},{n})')
    for t in ['1', '2', '3', '11', '16', '4']: add(f'WEEKDAY({d},{t})', f'WEEKNUM({d},{t})')
    add(f'WORKDAY({d},10)', f'WORKDAY({d},-3)', f'WORKDAY({d},5,D!F1:F4)', f'NETWORKDAYS({d},45000)', f'NETWORKDAYS(44200,{d},D!F1:F4)', f'NETWORKDAYS.INTL({d},44300,11)', f'WORKDAY.INTL({d},7,"0000011")')
for a, b in itertools.product(['44197', '44255', '43890', '44316', '45351'], ['44255', '45657', '45382', '45350', '45716']):
    for u in ['Y', 'M', 'D', 'YM', 'MD', 'YD']: add(f'DATEDIF({a},{b},"{u}")')
    for k in range(5): add(f'YEARFRAC({a},{b},{k})')
    add(f'DAYS({b},{a})', f'DAYS360({a},{b})', f'DAYS360({a},{b},TRUE)')
add('DATE(2024,2,29)', 'DATE(2023,2,29)', 'DATE(2024,13,1)', 'DATE(2024,0,1)', 'DATE(2024,1,0)', 'DATE(2024,-5,-10)', 'DATE(1900,1,1)', 'DATE(1900,2,29)', 'DATE(1900,3,1)', 'DATE(99,1,1)', 'DATE(24,1,1)', 'DATE(-1,1,1)', 'DATE(2024,1.9,1.9)', 'TIME(12,30,0)', 'TIME(25,0,0)', 'TIME(0,90,0)', 'TIME(0,0,-1)', 'HOUR(0.99999)', 'MINUTE(0.5208333333)', 'SECOND(0.000011)', 'DATE(2024,3,1)-DATE(2024,2,1)', 'DATEDIF(44300,44200,"D")')

for r, n, p in itertools.product(['0.05/12', '0', '0.08', '-0.01'], ['12', '360', '1'], ['1000', '-250000']):
    add(f'PMT({r},{n},{p})', f'PMT({r},{n},{p},500,1)', f'FV({r},{n},-100,{p})', f'FV({r},{n},-100,{p},1)', f'PV({r},{n},-100,{p})', f'PV({r},{n},-100,{p},1)', f'IPMT({r},1,{n},{p})', f'PPMT({r},1,{n},{p})', f'IPMT({r},{n},{n},{p},0,1)', f'PPMT({r},{n},{n},{p},100)', f'NPER({r},-100,{p})', f'NPER({r},-3000,{p},0,1)')
add('RATE(12,-100,1000)', 'RATE(360,-1500,250000)', 'RATE(48,-200,8000,0,1)', 'RATE(10,0,-1000,2000)', 'RATE(12,100,1000)', 'NPV(0.1,D!H1:H5)', 'NPV(0.1,-1000,300,420,680)', 'NPV(0.1,D!A1:A9)', 'IRR(D!H1:H5)', 'IRR(D!B1:B5)', 'IRR(D!H1:H5,-0.2)', 'IRR({-100,110})', 'MIRR(D!H1:H5,0.1,0.12)', 'SLN(30000,7500,10)', 'SLN(1,2,0)', 'DB(1000000,100000,6,1,7)', 'DB(1000000,100000,6,2,7)', 'DB(1000000,100000,6,7,7)', 'DB(1000,100,5,3)', 'DDB(2400,300,10,1)', 'DDB(2400,300,10,10)', 'DDB(2400,300,10,2,1.5)', 'SYD(30000,7500,10,1)', 'EFFECT(0.0525,4)', 'NOMINAL(0.053543,4)', 'CUMIPMT(0.09/12,360,125000,13,24,0)', 'CUMPRINC(0.09/12,360,125000,13,24,0)', 'CORREL(D!B1:B10,D!D1:D10)', 'SLOPE(D!B1:B10,D!D1:D10)', 'INTERCEPT(D!B1:B10,D!D1:D10)', 'FORECAST(30,D!B1:B10,D!D1:D10)', 'RSQ(D!B1:B10,D!D1:D10)', 'CORREL(D!A1:A10,D!B1:B10)', 'SLOPE(D!A1:A2,D!B1:B3)', 'COVAR(D!B1:B10,D!D1:D10)', 'NORMSDIST(1.96)', 'NORMSDIST(-3)', 'NORMSINV(0.975)', 'NORMDIST(5,3,2,TRUE)', 'NORMDIST(5,3,2,FALSE)', 'NORMINV(0.3,10,2)', 'XNPV(0.1,D!H1:H4,D!F1:F4)', 'XIRR(D!H1:H5,{44197;44300;44400;44500;44900})', 'SUMXMY2(D!A1:A5,D!B1:B5)', 'SUMX2MY2(D!A1:A5,D!B1:B5)')
for _ in range(150):
    v = [round(random.uniform(-500, 500), random.choice([0, 1, 2, 6])) for _ in range(5)]
    a, b, c, d, e = v
    add(random.choice([f'({a}+{b})*{c}-{d}/{e or 1}', f'ROUND({a}*{b},2)+MOD({c},{abs(d) or 1})', f'SUM({a},{b},{c})/AVERAGE({d},{e},9999)', f'IF({a}>{b},{c},{d})&"|"&{e}', f'STDEV({a},{b},{c},{d},{e})', f'MEDIAN({a},{b},{c},{d})', f'{a}/7&""', f'TEXT({a}*{b},"#,##0.00")', f'ROUND({a}/{b or 1},3)', f'PERCENTILE({{{a},{b},{c},{d},{e}}},0.37)']))
ARR = ['SUM(D!A1:A5*D!B1:B5)', 'SUM(IF(D!G1:G10="x",D!B1:B10))', 'SUM(IF(D!G1:G10="x",D!B1:B10,0))', 'MAX(IF(D!G1:G10="y",D!B1:B10))', 'AVERAGE(IF(D!B1:B10>20,D!B1:B10))', 'SUM((D!G1:G10="x")*(D!B1:B10>20))', 'INDEX(D!B1:B10,MATCH(1,(D!G1:G10="y")*(D!D1:D10>5),0))', 'SUM(IFERROR(D!E1:E5,0))', 'SUM(LEN(D!C1:C10))', 'SUM(1/COUNTIF(D!G1:G9,D!G1:G9))', 'MIN(IF(D!A1:A5>0,D!A1:A5))', 'SUM(--(D!C1:C10="apple"))', 'MEDIAN(IF(D!G1:G10="x",D!B1:B10))', 'SUM(ROUND(D!A1:A5,0))', 'COUNT(1/(D!B1:B10>50))', 'SUM(IF(ISNUMBER(D!A1:A10),D!A1:A10,0))', 'SUM(D!J2:L4*D!J2:J4)', 'SUM(TRANSPOSE(D!J2:L2)*D!J2:J4)', 'SUM(MMULT(D!J2:L4,TRANSPOSE(D!J2:L4)))', 'SMALL(IF(D!G1:G10="x",ROW(D!G1:G10)),2)', 'LARGE(D!B1:B10*D!D1:D10,1)', 'STDEV(IF(D!G1:G10="x",D!B1:B10))', 'AND(D!B1:B10>5)', 'SUM(SMALL(D!B1:B10,{1,2,3}))', 'TEXTJOIN(",",TRUE,IF(D!G1:G10="x",D!C1:C10,""))']

C = list(dict.fromkeys(C))

def main():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'M'; d = wb.create_sheet('D')
    for k, v in DATA.items():
        if v is not None:
            d[k] = v
            if isinstance(v, str) and not v.startswith('='): d[k].data_type = 's'
    cases = []
    for i, f in enumerate(C, 1): ws.cell(i, 5).value = '=' + prefix(f); ws.cell(i, 5).data_type = 'f'; cases.append([f'E{i}', f, 0])
    for i, f in enumerate(ARR, 1): a = f'H{i}'; ws[a] = ArrayFormula(a, '=' + prefix(f)); cases.append([a, f, 1])
    # implicit intersection
    for i, f in enumerate(['D!B1:B10', 'D!B1:B10*2', 'ABS(D!A1:A10)', 'IF(D!B1:B10>25,"hi","lo")', 'D!B:B+1', 'D!A1:C3'], 1): ws.cell(i, 11).value = '=' + f; cases.append([f'K{i}', f, 0])
    with tempfile.TemporaryDirectory() as t:
        src = os.path.join(t, 'in.xlsx'); wb.save(src)
        subprocess.run(['soffice', f'-env:UserInstallation=file://{t}/profile', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', os.path.join(t, 'out'), src], check=True, capture_output=True, timeout=600)
        got = openpyxl.load_workbook(os.path.join(t, 'out', 'in.xlsx'), data_only=True)
        val = lambda c: ({'error': c.value} if c.data_type == 'e' else c.value.isoformat() if hasattr(c.value, 'isoformat') else c.value)
        # Dates come back as datetimes because of LibreOffice's automatic formats: read the raw number instead.
        import re, zipfile
        z = zipfile.ZipFile(os.path.join(t, 'out', 'in.xlsx')); raw = z.read('xl/worksheets/sheet1.xml').decode()
        rawv = {m[1]: m[3] for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*?)>(?:<f[^>]*?(?:/>|>.*?</f>))?<v>(.*?)</v>', raw, re.S) if not re.search(r't="(?!n)', m[2])}
        sheet = got['M']
        out = [[a, f, arr, float(rawv[a]) if a in rawv else val(sheet[a])] for a, f, arr in cases]
    with open(os.path.join(HERE, 'engine_oracle.json'), 'w') as fh:
        fh.write('{"data":' + json.dumps(DATA) + ',\n"cases":[\n' + ',\n'.join(json.dumps(c) for c in out) + '\n]}\n')
    print(len(out), 'cases')

if __name__ == '__main__': main()
