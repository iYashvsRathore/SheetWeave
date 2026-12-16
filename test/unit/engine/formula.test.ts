import { describe, expect, it } from 'vitest';
import { cellReference, columnIndex, columnLetters, fromR1C1, moveFormula, toR1C1 } from '../../../src/engine';

const at = (ref: string): { row: number; col: number } => {
  const m = /^([A-Z]+)(\d+)$/.exec(ref) as RegExpExecArray;
  return { row: Number(m[2]) - 1, col: columnIndex(m[1] as string) };
};

describe('column letters', () => {
  it.each([
    [0, 'A'],
    [25, 'Z'],
    [26, 'AA'],
    [701, 'ZZ'],
    [702, 'AAA'],
    [16_383, 'XFD'],
  ])('%i ↔ %s', (index, letters) => {
    expect(columnLetters(index)).toBe(letters);
    expect(columnIndex(letters)).toBe(index);
    expect(columnIndex(letters.toLowerCase())).toBe(index);
  });

  it('rejects invalid or out-of-range letters', () => {
    expect(columnIndex('XFE')).toBe(-1);
    expect(columnIndex('A1')).toBe(-1);
    expect(columnIndex('')).toBe(-1);
    expect(cellReference({ row: 4, col: 2 })).toBe('C5');
  });
});

describe('toR1C1', () => {
  it.each([
    ['D2*0.2', 'E2', 'RC[-1]*0.2'],
    ['ROUND(D102*0.2,2)', 'E102', 'ROUND(RC[-1]*0.2,2)'],
    ['$A$1+A$1+$A1', 'C3', 'R1C1+R1C[-2]+R[-2]C1'],
    ['SUM(B2:B10)', 'B11', 'SUM(R[-9]C:R[-1]C)'],
    ['SUMIF(Orders!C:C,A4,Orders!D:D)', 'B4', 'SUMIF(Orders!C[1]:C[1],RC[-1],Orders!C[2]:C[2])'],
    ['SUM(2:2,$4:$5)', 'A1', 'SUM(R[1]:R[1],R4:R5)'],
    ["'My Sheet'!A1&\"A1\"", 'B2', "'My Sheet'!R[-1]C[-1]&\"A1\""],
    ["'It''s'!B2", 'B2', "'It''s'!RC"],
    ['LOG10(A1)+ATAN2(A1,B1)', 'C1', 'LOG10(RC[-2])+ATAN2(RC[-2],RC[-1])'],
    ['Table1[[#This Row],[Amount]]*A1', 'B1', 'Table1[[#This Row],[Amount]]*RC[-1]'],
    ['[1]Sheet1!A1', 'A1', '[1]Sheet1!RC'],
    ['IF(ISERROR(A1),#N/A,#REF!)', 'B1', 'IF(ISERROR(RC[-1]),#N/A,#REF!)'],
    ['TAX2023+Rate1+_xlfn.XLOOKUP(A1,B:B,C:C)', 'D1', 'R[2022]C[13566]+Rate1+_xlfn.XLOOKUP(RC[-3],C[-2]:C[-2],C[-1]:C[-1])'],
    ['A1#+1.5E+3', 'B1', 'RC[-1]#+1.5E+3'],
    ['XFE1+A0+"unterminated', 'A1', 'XFE1+A0+"unterminated'],
    ['a1+b2', 'C3', 'R[-2]C[-2]+R[-1]C[-1]'],
    ['#BOGUS+Sheet1:Sheet3!A1', 'A1', '#BOGUS+Sheet1:Sheet3!RC'],
  ])('%s at %s → %s', (formula, ref, expected) => {
    expect(toR1C1(formula, at(ref))).toBe(expected);
  });

  it('maps unqualified columns through a column map but leaves other sheets alone', () => {
    // Incoming inserted a column before C, so its D is the unified C.
    const map = (col: number): number => (col >= 3 ? col - 1 : col);
    expect(toR1C1('B2*2+Other!B2', at('D2'), map)).toBe(toR1C1('B2*2+Other!B2', at('C2')).replace('Other!RC[-1]', 'Other!RC[-2]'));
    expect(toR1C1('$D$1', at('A1'), map)).toBe('R1C3');
  });
});

describe('fromR1C1', () => {
  it.each([
    ['RC[-1]*0.2', 'E5', 'D5*0.2'],
    ['R1C1+R1C[-2]+R[-2]C1', 'C3', '$A$1+A$1+$A1'],
    ['SUM(R[-9]C:R[-1]C)', 'B11', 'SUM(B2:B10)'],
    ['R[1]:R[1]+C[1]:C[2]+R2:R3+C1:C1', 'A1', '2:2+B:C+$2:$3+$A:$A'],
    ['rc[1]', 'A1', 'B1'],
    ['R[-1]C+RC[-1]', 'A1', '#REF!+#REF!'],
    ['R[-1]:R+C[-1]:C', 'A1', '#REF!+#REF!'],
    ['ROUND(RC[-1],2)&COUNTA(C:C)', 'B1', 'ROUND(A1,2)&COUNTA(B:B)'],
  ])('%s at %s → %s', (formula, ref, expected) => {
    expect(fromR1C1(formula, at(ref))).toBe(expected);
  });

  it('round-trips A1 formulas at any position', () => {
    const formulas = ['D2*0.2', '$A$1+B$3+$C4', 'SUM(Orders!A2:A101)', 'COUNTA(B:B)+SUM(3:4)', "'Q3 Final'!B2&\"x\""];
    for (const formula of formulas) {
      for (const ref of ['E5', 'Z100', 'AA2000']) {
        expect(fromR1C1(toR1C1(formula, at(ref)), at(ref))).toBe(formula);
      }
    }
  });

  it('moves formulas the way Excel copies cells', () => {
    expect(moveFormula('ROUND(D2*0.2,2)', at('E2'), at('E7'))).toBe('ROUND(D7*0.2,2)');
    expect(moveFormula('$A$1+A1', at('B2'), at('C3'))).toBe('$A$1+B2');
    expect(moveFormula('A1', at('B2'), at('A1'))).toBe('#REF!');
  });
});
