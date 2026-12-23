import assert from 'node:assert/strict';
import { evaluateFormula, rewriteFormulaReferences } from '../src/lib/formula.js';

let checks = 0;
const check = {
  equal(actual, expected, message) {
    checks += 1;
    assert.equal(actual, expected, message);
  },
  throws(callback, expected, message) {
    checks += 1;
    assert.throws(callback, expected, message);
  }
};

const cells = {
  A1: 1, B1: 2, A2: 3, B2: 4,
  D1: '甲', E1: 10, D2: '乙', E2: 20, D3: '丙', E3: 30,
  G1: 80, G2: 59, H1: '=1/0', H2: '=IF(G2>=60,"达标","未达标")',
  I1: '文本', I2: '2', I3: '', I4: true
};
const getCell = (reference) => cells[reference] ?? '';
const evaluate = (formula) => evaluateFormula(formula, getCell);

check.equal(evaluate('=SUM(A1:B2)'), 10);
check.equal(evaluate('=AVERAGE(A1:B2)'), 2.5);
check.equal(evaluate('=IF(G2>=60,"达标","未达标")'), '未达标');
check.equal(evaluate('=IFERROR(H1,99)'), 99);
check.equal(evaluate('=VLOOKUP("乙",D1:E3,2,FALSE)'), 20);
check.equal(evaluate('=INDEX(D1:E3,3,2)'), 30);
check.equal(evaluate('=MATCH("丙",D1:D3,0)'), 3);
check.equal(evaluate('=COUNTIF(G1:G2,">=60")'), 1);
check.equal(evaluate('=SUMIF(D1:D3,"乙",E1:E3)'), 20);
check.equal(evaluate('=TEXT(0.125,"0.0%")'), '12.5%');
check.equal(evaluate('=CONCAT("A","B")'), 'AB');
check.throws(() => evaluate('=H1'), /除数/);
check.equal(evaluate('=D1'), '甲');
check.equal(evaluate('=I3'), 0);
check.equal(evaluate('=I2+1'), 3);
check.equal(evaluate('=$A$1+$B$1'), 3);
check.equal(evaluate('=SUM($A$1:$B$2)'), 10);
check.throws(() => evaluate('=I1+1'), /文本不能参与数值运算/);
check.throws(() => evaluate('=IF(I1,1,2)'), /文本不能参与数值运算/);
check.equal(evaluate('=IF(I4,1,2)'), 1);
check.equal(evaluate('=SUM(D1:E1)'), 10);
check.equal(evaluate('=COUNT(D1:E1)'), 1);
check.equal(evaluate('=COUNT(H1)'), 0);
check.equal(evaluate('=COUNT(H1:H2)'), 0);
check.equal(evaluate('=COUNTA(H1:H2)'), 2);
check.equal(evaluate('=SUMIF(H1:H2,">0",D1:D1)'), 0);
check.equal(evaluate('=ISNUMBER(I1)'), 0);
check.equal(evaluate('=ISNUMBER(I2)'), 0);
check.equal(evaluate('=ISNUMBER(A1)'), 1);
check.equal(evaluate('=ISTEXT(D1)'), 1);
check.equal(evaluate('=I1&"A1"'), '文本A1');
check.equal(evaluate('="1"=1'), 0);
check.equal(evaluate('="甲"="甲"'), 1);
check.throws(() => evaluate('=AVERAGE(I3:I3)'), /平均值范围为空/);

const sheets = {
  Sheet1: { A1: 5, B1: '=Sheet2!A1', C1: "='Sheet 2'!A1" },
  Sheet2: { A1: 7 },
  'Sheet 2': { A1: '跨表文本' }
};
const crossSheet = (reference) => {
  const separator = reference.lastIndexOf('!');
  const sheetName = separator >= 0 ? reference.slice(0, separator).replace(/^'|'$/g, '') : 'Sheet1';
  const key = (separator >= 0 ? reference.slice(separator + 1) : reference).toUpperCase();
  const sheet = Object.keys(sheets).find((name) => name.toLowerCase() === sheetName.toLowerCase());
  const raw = sheets[sheet]?.[key] ?? '';
  if (typeof raw === 'string' && raw.startsWith('=')) return evaluateFormula(raw, crossSheet);
  return raw;
};
check.equal(evaluateFormula('=Sheet2!A1*2', crossSheet), 14);
check.equal(evaluateFormula('=SUM(Sheet2!A1:A1)', crossSheet), 7);
check.equal(evaluateFormula("='Sheet 2'!A1", crossSheet), '跨表文本');
check.throws(() => evaluateFormula("='Sheet 2'!A1+1", crossSheet), /文本不能参与数值运算/);

check.equal(
  rewriteFormulaReferences('=A1+$B$2+Sheet2!A3:A4+"A9"', (reference) => ({
    ...reference,
    row: reference.row + 1,
    end: reference.end ? { ...reference.end, row: reference.end.row + 1 } : null
  })),
  '=A2+$B$3+Sheet2!A4:A5+"A9"'
);
check.equal(
  rewriteFormulaReferences('=SUM(A1:A3)', () => '#REF!'),
  '=SUM(#REF!)'
);

// Function arguments and ranges must not silently discard calculation errors.
check.throws(() => evaluate('=SUM(1,1/0)'), /除数/);
for (const formula of ['=AVERAGE(1,1/0)', '=MIN(1,1/0)', '=MAX(1,1/0)', '=SUM(1,IF(TRUE,1/0,9))']) {
  check.throws(() => evaluate(formula), /除数/);
}
check.throws(() => evaluate('=SUM(1,ABS((1/0)+SUM(2,3)))'), /除数/);
check.equal(evaluate('=LEFT("abc",1/0)'), '');
check.equal(String(evaluate('=DATE(2026,1/0,1)')).includes('NaN'), true);
check.equal(evaluate('=IFERROR(SUM(1,1/0),99)'), 99);
check.equal(evaluate('=COUNT(1,1/0)'), 1);
check.equal(evaluate('=COUNTA(1,1/0)'), 2);
check.equal(evaluate('=COUNT(H1)'), 0);
check.equal(evaluate('=COUNT(H1:H2)'), 0);
check.equal(evaluate('=SUM(H1:H2)'), 0);
check.equal(evaluate('=IFERROR(SUM(H1:H2),99)'), 0);
check.equal(evaluate('=ISERROR(SUM(1,1/0))'), 1);
check.equal(evaluate('=IF(TRUE,7,SUM(1,1/0))'), 7);
check.equal(evaluate('=IF(FALSE,SUM(1,1/0),8)'), 8);
check.equal(evaluate('=IFERROR(7,1/0)'), 7);
check.equal(evaluate('=IFERROR(IF(FALSE,1/0,8),9)'), 8);
check.equal(evaluateFormula('=SUM(A1:A2)', (key) => ({ A1: '=2+3', A2: 4 })[key]), 4);
check.throws(() => evaluateFormula('=SUM(A1,A2)', (key) => key === 'A1' ? 1 : { formulaError: true, message: '单元格错误' }), /单元格错误/);
check.throws(() => evaluateFormula('=SUM(1,1/0)', () => ''), /除数/);
for (const formula of ['=IF(TRUE,7,A1)', '=IF(FALSE,A1,7)', '=IFERROR(7,A1)']) {
  check.equal(evaluateFormula(formula, () => { throw new Error('不应读取未选中的分支'); }), 7);
}

console.log(JSON.stringify({ passed: true, checks }, null, 2));
