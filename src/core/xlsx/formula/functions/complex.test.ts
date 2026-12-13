// Expected strings are the worked examples in Microsoft's function reference.
import { describe, expect, it } from 'vitest';
import { calc, E } from '../test-helpers';
import { parseComplex } from './complex';

describe('complex numbers', () => {
	it('keeps the negative real IMSQRT branch and its Excel polar residual', () => {
		// Native Excel 16 results before and after reopening the workbook.
		for (const [formula, expected] of [
			['IMSQRT("-1")', '6.1257422745431E-17+i'],
			['IMSQRT("-2")', '8.66310780426106E-17+1.4142135623731i'],
			['IMSQRT("-3")', '1.06100968535812E-16+1.73205080756888i'],
			['IMSQRT("-4")', '1.22514845490862E-16+2i'],
			['IMSQRT("-9")', '1.83772268236293E-16+3i'],
			['IMSQRT("-1e-20")', '6.1257422745431E-27+0.0000000001i'],
			['IMSQRT("-1e-30")', '6.1257422745431E-32+0.000000000000001i'],
			['IMSQRT("-1e-40")', '6.1257422745431E-37+1E-20i'],
			['IMSQRT("-1e-100")', '6.1257422745431E-67+1E-50i'],
			['IMSQRT("-1e-153")', '1.93712979467367E-93+3.16227766016838E-77i'],
			['IMSQRT("-1e-154")', '0'],
			['IMSQRT("-1.49166814624004e-154")', '0'],
			['IMSQRT("-1.492e-154")', '7.48243809689554E-94+1.2214745187682E-77i'],
			['IMSQRT("-1.5e-154")', '7.50247143421331E-94+1.22474487139159E-77i'],
			['IMSQRT("-1e-309")', '0'],
			['IMSQRT("-1e-310")', E.NUM],
			['IMSQRT("-1e154")', '6.1257422745431E+60+1E+77i'],
			['IMSQRT("-1.3407e154")', '7.09291124840969E+60+1.15788600475176E+77i'],
			['IMSQRT("-1.34079e154")', E.NUM],
			['IMSQRT("-1e308")', E.NUM],
			['IMSQRT("-4-0j")', '1.22514845490862E-16+2j'],
			['IMSQRT("-4+0j")', '1.22514845490862E-16+2j'],
			['IMSQRT("-0")', '0'],
			['IMSQRT("-1e-300+0j")', '0'],
			['IMSQRT(-1)', '6.1257422745431E-17+i'],
			['IMSQRT(-(2^-511))', '7.48160592085527E-94+1.22133866975546E-77i'],
			['IMSQRT(-(2^512))', E.NUM],
		] as const) {
			expect(calc(formula), formula).toEqual(expected);
		}
	});

	it('matches the positive real IMSQRT path at the squared numeric range limits', () => {
		// Native Excel 16 results survived a workbook save and reopen.
		for (const [formula, expected] of [
			['IMSQRT("1e-163")', '0'],
			['IMSQRT("1e-154")', '0'],
			['IMSQRT("1.49166814624004e-154")', '0'],
			['IMSQRT("1.492e-154")', '1.2214745187682E-77'],
			['IMSQRT(2^-511)', '1.22133866975546E-77'],
			['IMSQRT((2^-511)*0.999999999999999)', '0'],
			['IMSQRT("1e-150")', '1E-75'],
			['IMSQRT("1e-40")', '1E-20'],
			['IMSQRT("1e-38")', '0.0000000000000000001'],
			['IMSQRT("1.1e-14")', '1.04880884817015E-07'],
			['IMSQRT("1.3407e154")', '1.15788600475176E+77'],
			['IMSQRT("1.34079e154")', E.NUM],
			['IMSQRT(2^512)', E.NUM],
			['IMSQRT("1e308+0j")', E.NUM],
			['IMSQRT("2e-154-0j")', '1.4142135623731E-77'],
			['IMSQRT("1e-309")', '0'],
			['IMSQRT("1e-310")', E.NUM],
			['IMSQRT("0e-309")', E.NUM],
			['IMSQRT("4-0j")', '2'],
		] as const) {
			expect(calc(formula), formula).toEqual(expected);
		}
	});

	it('normalizes IMARGUMENT text coefficients before choosing the quadrant', () => {
		// Captured in desktop Excel 16 after saving and reopening the workbook.
		for (const [formula, expected] of [
			['IMARGUMENT("1e-308")', E.DIV0],
			['IMARGUMENT("0+1e-309i")', E.DIV0],
			['IMARGUMENT("1e-310")', E.NUM],
			['IMARGUMENT("0e309")', E.NUM],
			['IMARGUMENT("1e308")', E.NUM],
			['IMARGUMENT("1e-305-1e-310j")', E.NUM],
			['IMARGUMENT("-1-0i")', Math.PI],
			['IMARGUMENT("-1-1e-309i")', Math.PI],
			['IMARGUMENT("1-1e-308i")', 0],
			['IMARGUMENT("1-2.22507385850720e-308i")', 0],
			['IMARGUMENT("1e-308+1e307i")', Math.PI / 2],
			['IMARGUMENT(-1e307*10)', Math.PI],
			['IMARGUMENT(1.79e307*10)', 0],
			['IMARGUMENT(NA())', E.NA],
			['IMARGUMENT(TRUE)', E.VALUE],
		] as const) {
			expect(calc(formula), formula).toEqual(expected);
		}
	});

	it('keeps finite IMDIV quotients at extreme decimal scales', () => {
		// Desktop Excel 16, pure text operands; small components remain significant here.
		for (const [formula, expected] of [
			['IMDIV("1E+200+1E+200i","1E+200+1E+200i")', '1'],
			['IMDIV("1E-200+1E-200i","1E-200")', '1+i'],
			['IMDIV("1E-160","1E-160")', '1'],
			['IMDIV("1E+154","1E+154")', '1'],
			['IMDIV("1E+155","1E+155")', '1'],
			['IMDIV("1E-161","1E-161")', '1'],
			['IMDIV("1E-162","1E-162")', '1'],
			['IMDIV("1E-200j","1")', '1E-200j'],
			['IMDIV("0.1+0.2i","0.1")', '1+2i'],
			['IMDIV("9.99E+307","2")', '4.995E+307'],
			['IMDIV("1","1E+200")', '1E-200'],
			['IMDIV("1","1E-200")', '1E+200'],
			['IMDIV("1+2j","1E-200j")', '2E+200-1E+200j'],
			['IMDIV("1E-20+1i","1")', '1E-20+i'],
		] as const) {
			expect(calc(formula), formula).toBe(expected);
		}
		expect(calc('IMDIV("1E+308","2")')).toEqual(E.NUM);
		expect(calc('IMDIV("1","1E+309")')).toEqual(E.NUM);
		expect(calc('IMDIV("1+2j","0")')).toEqual(E.NUM);
	});

	it('stops IMSUM at the first overflowing component, using the triggering operand type', () => {
		expect(calc('IMSUM(9E307,9E307,NA())')).toEqual(E.NUM);
		expect(calc('IMSUM(9E307,"9E307",NA())')).toEqual(E.VALUE);
		expect(calc('IMSUM("9E307",9E307,NA())')).toEqual(E.NUM);
		expect(calc('IMSUM("9E307i","9E307i",NA())')).toEqual(E.VALUE);
		expect(calc('IMSUM(NA(),9E307,9E307)')).toEqual(E.NA);
		expect(calc('IMSUM("5E307i","5E307i",NA())')).toEqual(E.NA);
		expect(calc('IMSUM({9E307,9E307},NA())')).toEqual(E.NUM);
		expect(calc('IMSUM(A1:A2,NA())', { A1: 9e307, A2: '9E307' })).toEqual(E.VALUE);
	});

	it('preserves Excel IMSUM coefficient precision and overflow', () => {
		// Observed in desktop Excel 16 before and after saving and reopening.
		for (const [formula, expected] of [
			['IMSUM("1E-16+2j","-j")', '0.0000000000000001+j'],
			['IMSUM("2+1E-16j",-1)', '1+0.0000000000000001j'],
			['IMSUM("1E-200+1j","-j")', '1E-200'],
			['IMSUM("1.234567890123456+2j",0)', '1.23456789012345+2j'],
			['IMSUM("1.000000000000001+2j","-1-j")', 'j'],
			['IMSUM("1E-309j",1)', '1'],
			['IMSUM("-3E-308+1j","2.5E-308")', '-0+j'],
			['IMSUM("1+2.5E-308j","-3E-308j")', '1-0j'],
			['IMSUM("3E-308","-2.5E-308","3E-308")', '3.5E-308'],
			['IMSUM("9E307i","2E307i")', '1.1E+308i'],
			['IMSUM(9E307,8E307,-8E307)', '9E+307'],
		] as const) {
			expect(calc(formula), formula).toBe(expected);
		}
		expect(calc('IMSUM("1E308+3i",0)')).toEqual(E.NUM);
		expect(calc('IMSUM("1E-999j",0)')).toEqual(E.NUM);
		expect(calc('IMSUM(9E307,9E307,-9E307)')).toEqual(E.NUM);
		expect(calc('IMSUM(A1:A4)', { A1: '1E-16+2j', A4: '-j' })).toBe('0.0000000000000001+j');
	});
	it('COMPLEX builds the text form, omitting a coefficient of 1', () => {
		expect(calc('COMPLEX(3,4)')).toBe('3+4i');
		expect(calc('COMPLEX(3,4,"j")')).toBe('3+4j');
		expect(calc('COMPLEX(0,1)')).toBe('i');
		expect(calc('COMPLEX(0,-1,"j")')).toBe('-j');
		expect(calc('COMPLEX(5,0)')).toBe('5');
		expect(calc('COMPLEX(3,4,"k")')).toEqual(E.VALUE);
	});

	it('preserves explicit small coefficients and Excel decimal-width limits in COMPLEX', () => {
		// Captured from a saved and reopened desktop Excel 16 workbook.
		for (const [formula, expected] of [
			['COMPLEX(1E-16,2)', '0.0000000000000001+2i'],
			['COMPLEX(2,1E-16)', '2+0.0000000000000001i'],
			['COMPLEX(1E-20,2E-25)', '1E-20+2E-25i'],
			['COMPLEX(2,-1E-17,"j")', '2-0.00000000000000001j'],
			['COMPLEX(-1.2E-16,2)', '-0.00000000000000012+2i'],
			['COMPLEX(1E-19,2)', '0.0000000000000000001+2i'],
			['COMPLEX(1.23456789012345E-5,2)', '0.0000123456789012345+2i'],
			['COMPLEX(1.23456789012345E-6,2)', '1.23456789012345E-06+2i'],
			['COMPLEX(1E20,0)', '100000000000000000000'],
			['COMPLEX(1E21,0)', '1E+21'],
			['COMPLEX(-1E20,0)', '-100000000000000000000'],
			['COMPLEX(-1E21,0)', '-1E+21'],
			['COMPLEX(1E-307,2)', '1E-307+2i'],
			['COMPLEX(0,0)', '0'],
			['COMPLEX(1E-19,-1E-19,"j")', '0.0000000000000000001-0.0000000000000000001j'],
		] as const) {
			expect(calc(formula), formula).toBe(expected);
		}
		expect(calc('IMREAL(COMPLEX(1E-16,2))')).toBe(1e-16);
		expect(calc('IMAGINARY(COMPLEX(2,1E-16))')).toBe(1e-16);
	});

	it('rejects oversized text coefficients when reading either complex part', () => {
		// Excel 16 rejects either invalid coefficient, even when reading the other one.
		for (const input of ['1E+308', '-1E+308', '1E+309', '3+1E+308i', '1E+308+3j', '-1E+308i']) {
			for (const functionName of ['IMREAL', 'IMAGINARY'])
				expect(calc(`${functionName}("${input}")`), input).toEqual(E.NUM);
		}
		expect(calc('IMREAL("9.99E+307+3i")')).toBe(9.99e307);
		expect(calc('IMAGINARY("9.99E+307+3i")')).toBe(3);
		expect(calc('IMREAL("3-9.99E+307j")')).toBe(3);
		expect(calc('IMAGINARY("3-9.99E+307j")')).toBe(-9.99e307);
		expect(calc('IMREAL(9E307+1E307)')).toBe(1e308);
		expect(calc('IMAGINARY(9E307+1E307)')).toBe(0);
		expect(calc('IMREAL("1E-200")')).toBe(1e-200);
		expect(calc('IMAGINARY("1E-200j")')).toBe(1e-200);
	});

	it('reads the parts and the modulus and argument', () => {
		expect(calc('IMREAL("6-9i")')).toBe(6);
		expect(calc('IMAGINARY("3+4i")')).toBe(4);
		expect(calc('IMAGINARY("-j")')).toBe(-1);
		expect(calc('IMABS("5+12i")')).toBe(13);
		expect(calc('IMARGUMENT("3+4i")')).toBeCloseTo(0.927295218, 8);
		expect(calc('IMARGUMENT(0)')).toEqual(E.DIV0);
		expect(calc('IMCONJUGATE("3+4i")')).toBe('3-4i');
	});

	it('conjugates small coefficients without dropping them and keeps the source unit', () => {
		// Captured in desktop Excel 16 before and after saving and reopening the workbook.
		for (const [formula, expected] of [
			['IMCONJUGATE("1E-16+2E-16j")', '0.0000000000000001-0.0000000000000002j'],
			['IMCONJUGATE("1E-28+2j")', '1E-28-2j'],
			['IMCONJUGATE("2+1E-28j")', '2-1E-28j'],
			['IMCONJUGATE("1E-19")', '0.0000000000000000001'],
			['IMCONJUGATE("1E-20")', '1E-20'],
			['IMCONJUGATE("-1E-20j")', '1E-20j'],
			['IMCONJUGATE("1E-16-0j")', '0.0000000000000001'],
			['IMCONJUGATE("0+1j")', '-j'],
			['IMCONJUGATE("0-1j")', 'j'],
			['IMCONJUGATE("9E307+9E307j")', '9E+307-9E+307j'],
			['IMCONJUGATE("9.999999999999999E+307")', '9.99999999999999E+307'],
			['IMCONJUGATE("1.234567890123456E16")', '12345678901234500'],
			['IMCONJUGATE("1E-309")', '0'],
			['IMCONJUGATE("1000E-310")', '1E-307'],
			['IMCONJUGATE("3+2.22507385850720E-308j")', '3'],
			['IMCONJUGATE("2.22507385850721E-308j")', '-2.22507385850721E-308j'],
			['IMCONJUGATE("0E-308")', '0'],
			['IMCONJUGATE(-POWER(2,-1022))', '-0'],
			['IMCONJUGATE(9E307+1E307)', '1E+308'],
		] as const) {
			expect(calc(formula), formula).toBe(expected);
		}
		for (const text of ['1E+308', '1E+308j', '1E+999', '3+1E-310j', '1E-999+3j', '0E-309'])
			expect(calc(`IMCONJUGATE("${text}")`), text).toEqual(E.NUM);
		expect(calc('IMCONJUGATE(TRUE)')).toEqual(E.VALUE);
		expect(calc('IMCONJUGATE(NA())')).toEqual(E.NA);
	});

	it('matches desktop Excel when subtracting small and extreme complex coefficients', () => {
		// Observed in Excel 16 before and after saving and reopening.
		for (const [formula, expected] of [
			['IMSUB("1E-16+2j","1j")', '0.0000000000000001+j'],
			['IMSUB("2+1E-16j",1)', '1+0.0000000000000001j'],
			['IMSUB("1E-16+1j","1j")', '0.0000000000000001'],
			['IMSUB("1+2j","0j")', '1+2j'],
			['IMSUB("1+2j","1i")', '#NUM!'],
			['IMSUB("1+0j","1i")', '#NUM!'],
			['IMSUB("1+0j","0j")', '1'],
			['IMSUB("1E-200+1j","1j")', '1E-200'],
			['IMSUB("1E-309+1j","1j")', '0'],
			['IMSUB("1E-309j","0j")', '0'],
			['IMSUB(POWER(2,-1022),0)', '0'],
			['IMSUB("2.22507385850720E-308",0)', '0'],
			['IMSUB("9.99E+307+3i",0)', '9.99E+307+3i'],
			['IMSUB("1E308+3i",0)', '#NUM!'],
			['IMSUB(9E307,-9E307)', '0'],
			['IMSUB("1E-999j",0)', '#NUM!'],
			['IMSUB("1+1E-16j",0)', '1+0.0000000000000001j'],
			['IMSUB("999999999999999+2j","999999999999998+1j")', '1+j'],
			['IMSUB("1.000000000000001+2j","1+1j")', 'j'],
			['IMSUB("1.000000000000001+2j",1)', '2j'],
			['IMSUB("1.000000000000001+2j",0)', '1+2j'],
			['IMSUB("1+2j","1+2j")', '0'],
			['IMSUB("1+2j","1+1.99999999999999j")', '9.99200722162641E-15j'],
			['IMSUB("1+2j","1+1.999999999999999j")', '9.99200722162641E-15j'],
			['IMSUB("0.3+2j","0.2+1j")', '0.1+j'],
			['IMSUB("2.00000000000000+1j","1.99999999999999+1j")', '9.99200722162641E-15'],
			['IMSUB("2.00000000000000+1j","1.999999999999999+1j")', '9.99200722162641E-15'],
			['IMSUB("1.234567890123456+2j",0)', '1.23456789012345+2j'],
			['IMSUB("1.234567890123454+2j",0)', '1.23456789012345+2j'],
			['IMSUB(9E307,-1E307)', '1E+308'],
			['IMSUB(8E307,-1E307)', '9E+307'],
			['IMSUB(8E307,-2E307)', '1E+308'],
			['IMSUB(8E307,-3E307)', '1.1E+308'],
			['IMSUB(-8E307,2E307)', '-1E+308'],
			['IMSUB(9E307+1E307,0)', '1E+308'],
			['IMSUB(9E307+1E307,9E307+1E307)', '0'],
			['IMSUB(9E307+1E307,9E307)', '1E+307'],
			['IMSUB("9E307+9E307j","0-9E307j")', '9E+307'],
			['IMSUB("9E307+8E307j","0-3E307j")', '9E+307+1.1E+308j'],
			['IMSUB("9E307+8E307j","-3E307+0j")', '1.2E+308+8E+307j'],
			['IMSUB("1E-310+2j",0)', '#NUM!'],
			['IMSUB("0e-500+2j",0)', '#NUM!'],
			['IMSUB("-1E-309j",0)', '0'],
			['IMSUB(-POWER(2,-1022),0)', '-0'],
			['IMSUB(0,POWER(2,-1022))', '-0'],
			['IMSUB(0,"9.99E+307+3i")', '-9.99E+307-3i'],
			['IMSUB("0.01+2j","0.00999999999999999+1j")', '1.04083408558608E-17+j'],
			['IMSUB("1+0.00000000000000000001j",0)', '1+1E-20j'],
			['IMSUB("1+0.000000000000000000001j",0)', '1+1E-21j'],
			['IMSUB("1+2j",TRUE)', '#VALUE!'],
			['IMSUB(NA(),"bad")', '#N/A'],
			['IMSUB("bad",NA())', '#NUM!'],
			['IMSUB(X100,"1+j")', '-1-j'],
			['IMSUB(X100,X99)', '0'],
			['IMSUB(1,1.000000000000001)', '0'],
			['IMSUB(1,1+1E-15)', '-1.11022302462516E-15'],
			['IMSUB(1+1E-15,1)', '1.11022302462516E-15'],
			['IMSUB(1,1+1E-16)', '0'],
			['IMSUB("1",1+1E-15)', '-1.11022302462516E-15'],
			['IMSUB(1+1E-15,"1")', '1.11022302462516E-15'],
			['IMSUB("1-1E-309j",0)', '1'],
			['IMSUB("-2.2E-308+1j","1j")', '0'],
			['IMSUB("-2.2E-308+2j","1j")', 'j'],
			['IMSUB("-2.2E-308",0)', '0'],
			['IMSUB(0,"2.2E-308")', '0'],
			['IMSUB("2.2E-308","4.4E-308")', '-4.4E-308'],
			['IMSUB("2.23E-308","4.46E-308")', '-2.23E-308'],
			['IMSUB("1E-309+1j","2E-309")', 'j'],
			['IMSUB("1E-309+1j","2E-309+1j")', '0'],
			['IMSUB("1E-309+1j","2E-309+2j")', '-j'],
			['IMSUB("9E307+9E307j","-9E307+0j")', '9E+307j'],
			['IMSUB("-9E307+9E307j","9E307+0j")', '9E+307j'],
			['IMSUB("-9E307-9E307j","9E307+9E307j")', '0'],
			['IMSUB("9E307","-8.97693134862315E307")', '1.79769313486232E+308'],
			['IMSUB("9E307","-8.97693134862316E307")', '0'],
			['IMSUB(0,"-0j")', '0'],
		] as const) {
			const result = calc(formula);
			expect(
				typeof result === 'object' && result && 'error' in result ? result.error : result,
				formula,
			).toBe(expected);
		}
	});

	it('does arithmetic', () => {
		expect(calc('IMSUM("3+4i","5-3i")')).toBe('8+i');
		expect(calc('IMSUB("13+4i","5+3i")')).toBe('8+i');
		expect(calc('IMPRODUCT("3+4i","5-3i")')).toBe('27+11i');
		expect(calc('IMDIV("-238+240i","10+24i")')).toBe('5+12i');
		expect(calc('IMPOWER("2+3i",3)')).toBe('-46+9i');
		expect(calc('IMDIV("1","0")')).toEqual(E.NUM);
		expect(calc('IMSUM("1+i","2+2j")')).toEqual(E.VALUE);
	});

	it('matches Excel for positive real integer powers across the decimal range', () => {
		for (const [formula, expected] of [
			['IMPOWER("1E-200",-1)', '1E+200'],
			['IMPOWER("1E-160",-1)', '1E+160'],
			['IMPOWER("1E200",-1)', '1E-200'],
			['IMPOWER("1E-300",-1)', '1E+300'],
			['IMPOWER("1E-200+0j",-1)', '1E+200'],
			['IMPOWER("2E-154",-2)', '2.5E+307'],
			['IMPOWER("2.23E-308",-1)', '4.48430493273543E+307'],
			['IMPOWER("1E-19",1)', '0.0000000000000000001'],
			['IMPOWER("1E-20",1)', '1E-20'],
			['IMPOWER("2",-64)', '5.42101086242752E-20'],
			['IMPOWER("2",-65)', '2.71050543121376E-20'],
			['IMPOWER("1E200",-2)', '0'],
			['IMPOWER("1E-200",2)', '0'],
			['IMPOWER("1.9E-308",1)', '0'],
			['IMPOWER(9E307+1E307,0)', '1'],
			['IMPOWER(9E307+1E307,-1)', '0'],
			['IMPOWER("2.2250738585072014E-308",1)', '0'],
			['IMPOWER("2.22507385850721E-308",1)', '2.22507385850721E-308'],
			['IMPOWER(POWER(2,-1022),-1)', '4.49423283715579E+307'],
			['IMPOWER("1.49167E-154",-2)', '4.49422166682495E+307'],
			['IMPOWER("1E154",2)', '1E+308'],
			['IMPOWER("1.3E154",2)', '1.69E+308'],
		] as const) {
			expect(calc(formula), formula).toBe(expected);
		}
		for (const formula of [
			'IMPOWER("1E-200",-2)',
			'IMPOWER("1E200",2)',
			'IMPOWER("1.4E154",2)',
			'IMPOWER("1.49E-154",-2)',
			'IMPOWER("9.99E-155",-2)',
			'IMPOWER("2.2250738585072014E-308",-1)',
			'IMPOWER("1.9E-308",0)',
			'IMPOWER("1.9E-308",-1)',
			'IMPOWER("1E308",0)',
		]) {
			expect(calc(formula), formula).toEqual(E.NUM);
		}
	});

	it('retains explicit imaginary suffixes through zero coefficients and cancellation', () => {
		// Desktop Excel 16: explicit zero terms still constrain the suffix for the whole fold.
		expect(calc('IMSUM("2+0i","3+0j")')).toEqual(E.VALUE);
		expect(calc('IMSUM("0j","3+4i")')).toEqual(E.VALUE);
		expect(calc('IMSUM("i","-i",2,"3j")')).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(0,"j","1+i")')).toEqual(E.VALUE);
		expect(calc('IMPRODUCT("2+0j","3+0i")')).toEqual(E.VALUE);
		expect(calc('IMSUM("2+0j",3)')).toBe('5');
		expect(calc('IMSUM("2+0j","3+j")')).toBe('5+j');
		expect(calc('IMSUM("j","-j","3j")')).toBe('3j');
		expect(calc('IMSUM(IMSUM("i","-i"),"3j")')).toBe('3j');
		expect(calc('IMPRODUCT("2+0j","3+j")')).toBe('6+2j');
		expect(calc('IMSUB("2+0j","3+0i")')).toEqual(E.NUM);
		expect(calc('IMDIV("2+0j","3+i")')).toEqual(E.NUM);
		expect(calc('IMDIV(2,"3+4j")')).toBe('0.24-0.32j');
	});

	it('reports the first complex suffix conflict or operand error in traversal order', () => {
		expect(calc('IMSUM("0i","0j",NA())')).toEqual(E.VALUE);
		expect(calc('IMSUM("0i",NA(),"0j")')).toEqual(E.NA);
		expect(calc('IMPRODUCT("0i","0j",NA())')).toEqual(E.VALUE);
		expect(calc('IMPRODUCT("i",NA(),"j")')).toEqual(E.NA);
		const cells = { A1: '0i', A2: '0j', A3: '=NA()', A4: '3+4j', A6: '2+0j' } as const;
		expect(calc('IMSUM(A1:A3)', cells)).toEqual(E.VALUE);
		expect(calc('IMSUM(A3:A1)', cells)).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(A1:A3)', cells)).toEqual(E.VALUE);
		expect(calc('IMSUM(A4:A6)', cells)).toBe('5+4j');
		expect(calc('IMPRODUCT(A4:A6)', { ...cells, A5: 0 })).toBe('0');
	});

	it('does exponentials, logarithms and roots', () => {
		expect(calc('IMEXP("1+i")')).toBe('1.46869393991589+2.28735528717884i');
		expect(calc('IMLN("3+4i")')).toBe('1.6094379124341+0.927295218001612i');
		expect(calc('IMLOG10("3+4i")')).toBe('0.698970004336019+0.402719196273373i');
		expect(calc('IMLOG2("3+4i")')).toBe('2.32192809488736+1.33780421245098i');
		expect(calc('IMSQRT("1+i")')).toBe('1.09868411346781+0.455089860562227i');
	});

	it('does trigonometry', () => {
		expect(calc('IMSIN("3+4i")')).toBe('3.85373803791938-27.0168132580039i');
		expect(calc('IMCOS("1+i")')).toBe('0.833730025131149-0.988897705762865i');
		// Identities hold to the 15 digits the text form keeps.
		const real = (formula: string) => calc(`IMREAL(${formula})`) as number;
		const imag = (formula: string) => calc(`IMAGINARY(${formula})`) as number;
		const identity = 'IMSUM(IMPOWER(IMSIN("1+2i"),2),IMPOWER(IMCOS("1+2i"),2))';
		expect(real(identity)).toBeCloseTo(1, 10);
		expect(imag(identity)).toBeCloseTo(0, 10);
		const tan = 'IMTAN("1+2i")';
		const quotient = 'IMDIV(IMSIN("1+2i"),IMCOS("1+2i"))';
		expect(real(tan)).toBeCloseTo(real(quotient), 10);
		expect(imag(tan)).toBeCloseTo(imag(quotient), 10);
		expect(real('IMPRODUCT(IMSEC("1+i"),IMCOS("1+i"))')).toBeCloseTo(1, 10);
		expect(real('IMPRODUCT(IMCSCH("1+i"),IMSINH("1+i"))')).toBeCloseTo(1, 10);
		expect(real('IMPRODUCT(IMCOT("1+i"),IMSIN("1+i"))')).toBeCloseTo(real('IMCOS("1+i")'), 10);
	});

	it('distinguishes logicals, empty text and empty cells in complex operands', () => {
		// Excel 16 run and reopened on a sheet containing literals and real references.
		for (const fn of [
			'IMABS',
			'IMAGINARY',
			'IMARGUMENT',
			'IMCONJUGATE',
			'IMCOS',
			'IMCOSH',
			'IMCOT',
			'IMCSC',
			'IMCSCH',
			'IMEXP',
			'IMLN',
			'IMLOG10',
			'IMLOG2',
			'IMREAL',
			'IMSEC',
			'IMSECH',
			'IMSIN',
			'IMSINH',
			'IMSQRT',
			'IMTAN',
		]) {
			expect(calc(`${fn}(TRUE)`), fn).toEqual(E.VALUE);
			expect(calc(`${fn}(FALSE)`), fn).toEqual(E.VALUE);
			expect(calc(`${fn}(A1)`, { A1: true }), fn).toEqual(E.VALUE);
			expect(calc(`${fn}("TRUE")`), fn).toEqual(E.NUM);
			expect(calc(`${fn}("")`), fn).toEqual(E.NUM);
			expect(calc(`${fn}(A1)`, { A1: '=""' }), fn).toEqual(E.NUM);
			expect(calc(`${fn}(A1)`), fn).toEqual(calc(`${fn}(0)`));
			expect(calc(`${fn}(NA())`), fn).toEqual(E.NA);
		}
		expect(calc('IMDIV(TRUE,"3+4i")')).toEqual(E.VALUE);
		expect(calc('IMDIV("3+4i",FALSE)')).toEqual(E.VALUE);
		expect(calc('IMDIV("",NA())')).toEqual(E.NUM);
		expect(calc('IMDIV(A1,"2")')).toBe('0');
		expect(calc('IMPOWER(TRUE,1)')).toEqual(E.VALUE);
		expect(calc('IMSUB(TRUE,"1+i")')).toEqual(E.VALUE);
		expect(calc('IMSUM(A1:A2)', { A1: true, A2: '=NA()' })).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(A1:A1)', { A1: '=""' })).toEqual(E.NUM);
		expect(calc('IMSUM(A1:A1)')).toBe('0');
	});

	it('sparse products multiply by blank worksheet cells without skipping later errors', () => {
		expect(calc('IMPRODUCT(A1:A3)', { A1: '2+i', A3: 3 })).toBe('0');
		expect(calc('IMPRODUCT(A1:A3)', { A3: '2+i' })).toBe('0');
		expect(calc('IMPRODUCT(A1:A3)')).toBe('0');
		expect(calc('IMPRODUCT(A1:A3)', { A1: 'i', A3: 'j' })).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(A1:A3)', { A1: '=NA()', A3: 3 })).toEqual(E.NA);
		expect(calc('IMSUM(A1:A3)', { A1: '2+i', A3: 3 })).toBe('5+i');
	});
	it('rejects text that is not a complex number', () => {
		expect(calc('IMABS("3 + 4i")')).toEqual(E.NUM);
		expect(calc('IMABS("abc")')).toEqual(E.NUM);
		expect(calc('IMSUM(A1:A2)', { A1: '1+i', A2: '2-3i' })).toBe('3-2i');
	});
});

describe('IMPRODUCT overflow and sparse operand order', () => {
	it.each([
		['IMPRODUCT("1E200","1E200")', E.VALUE],
		['IMPRODUCT("1E200","1E200",NA())', E.VALUE],
		['IMPRODUCT(1E200,1E200,0)', E.VALUE],
		['IMPRODUCT(1E200,"1E200",NA())', E.VALUE],
		['IMPRODUCT("1E200",1E200,NA())', E.VALUE],
		['IMPRODUCT("1E200i","1E200i",NA())', E.VALUE],
		['IMPRODUCT("1E200+1E200i","1E200-1E200i",NA())', E.VALUE],
		['IMPRODUCT({1E200,1E200},NA())', E.VALUE],
		['IMPRODUCT(NA(),1E200,1E200)', E.NA],
		['IMPRODUCT(1E200,NA(),1E200)', E.NA],
		['IMPRODUCT(0,1E200,1E200,NA())', E.NA],
		['IMPRODUCT(1E155,1E153,NA())', E.NA],
		['IMPRODUCT(1E155,1E153)', '1E+308'],
		['IMPRODUCT("1E-200","1E-200","1E+200")', '0'],
	] as const)('matches Excel for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});

	it('applies missing referenced cells where they occur, without densifying large ranges', () => {
		const cells = { A2: 1e200, A3: 1e200, A4: '=NA()', A5: 1e200, A6: 1e200, A8: '=NA()' };
		expect(calc('IMPRODUCT(A1:A3)', cells)).toBe('0');
		expect(calc('IMPRODUCT(A1:A4)', cells)).toEqual(E.NA);
		expect(calc('IMPRODUCT(A5:A7)', cells)).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(A5:A8)', cells)).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(A1:A3,"j","i")', cells)).toEqual(E.VALUE);
		expect(calc('IMPRODUCT(A1:A1048576)', { A1048576: 2 })).toBe('0');
		expect(calc('IMPRODUCT(A1:B2)', { A1: 1e200, A2: 1e200, B2: 1 })).toBe('0');
		expect(calc('IMPRODUCT(A1:B2)', { A1: 1e200, B1: 1e200, B2: 1 })).toEqual(E.VALUE);
	});
});

describe('IMABS complex text range', () => {
	it.each([
		'IMABS("1E+308")',
		'IMABS("1E+308i")',
		'IMABS("1E+307+1E+308i")',
		'IMABS("1E+309")',
		'IMABS("1E-310i")',
		'IMABS("1E-310+1E-307i")',
		'IMABS("0E309")',
		'IMABS("0E-309")',
	])('returns #NUM! outside the native text range: %s', (formula) => {
		expect(calc(formula)).toEqual(E.NUM);
	});

	it.each([
		'IMABS("1E-309")',
		'IMABS("1E-308")',
		'IMABS("1E-308+1E-308i")',
		'IMABS("2.22507385850720E-308")',
		'IMABS("0E308")',
	])('returns zero for accepted subnormal text: %s', (formula) => expect(calc(formula)).toBe(0));

	it.each([
		['IMABS("9.99E+307+9.99E+307i")', 1.41279934881072e308],
		['IMABS("1E+200+1E+200i")', 1.4142135623731e200],
		['IMABS("1E-200+1E-200i")', 1.41421356237309e-200],
		['IMABS("1E-309+1E-307i")', 1e-307],
		['IMABS("2.22507385850721E-308")', 2.22507385850721e-308],
		['IMABS("3E-308i")', 3e-308],
	] as const)('keeps a finite modulus for %s', (formula, expected) => {
		const result = calc(formula);
		if (typeof result !== 'number') throw new Error(`Expected a number for ${formula}`);
		expect(result / expected).toBeCloseTo(1, 13);
	});

	it('does not apply the complex-text limit to worksheet numbers', () => {
		expect(calc('IMABS(A1)', { A1: 1.5e308 })).toBe(1.5e308);
		expect(calc('IMABS(A1)', { A1: -1e-200 })).toBe(1e-200);
		expect(calc('IMABS(TRUE)')).toEqual(E.VALUE);
		expect(calc('IMABS(NA())')).toEqual(E.NA);
	});
});

describe('IMEXP Excel coefficient range', () => {
	it.each([
		['IMEXP(0)', '1'],
		['IMEXP(1)', '2.71828182845905'],
		['IMEXP(-1)', '0.367879441171442'],
		['IMEXP(709)', '8.21840746155497E+307'],
		['IMEXP(709.78)', E.NUM],
		['IMEXP(710)', E.NUM],
		['IMEXP(-708)', '3.30755300363841E-308'],
		['IMEXP(-709)', '0'],
		['IMEXP(-744)', '0'],
		['IMEXP("1E+308")', E.NUM],
		['IMEXP("-1E+308")', E.NUM],
		['IMEXP("710+1.5707963267949i")', E.NUM],
		['IMEXP("709+i")', '4.44042450204208E+307+6.91555142022723E+307i'],
		['IMEXP("709.5+0.785398163397448i")', '9.58120014802378E+307+9.58120014802377E+307i'],
		['IMEXP("0+1E-20i")', '1+1E-20i'],
		['IMEXP("0+1E-28j")', '1+1E-28j'],
		['IMEXP("0+1E-30i")', '1+1E-30i'],
		['IMEXP("0+1E-308i")', '1'],
		['IMEXP("0+1E-307i")', '1+1E-307i'],
		['IMEXP("0+1E-320i")', E.NUM],
		['IMEXP("1E-320")', E.NUM],
		['IMEXP("-708+i")', '2.78320988327593E-308i'],
		['IMEXP("-708.3+i")', '0'],
		['IMEXP("3+4j")', '-13.1287830814622-15.200784463068j'],
		['IMEXP(TRUE)', E.VALUE],
		['IMEXP(NA())', E.NA],
		['IMEXP(A1)', '1'],
	] as const)('matches desktop Excel for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});
});

describe('IMEXP desktop angle range', () => {
	it.each([
		'IMEXP("134217727.000001i")',
		'IMEXP("-134217727.000001i")',
		'IMEXP("134217728i")',
		'IMEXP("134217728j")',
		'IMEXP("-134217729i")',
		'IMEXP("1+134217727.000001i")',
		'IMEXP("1-134217728i")',
		'IMEXP("5+1E+26j")',
		'IMEXP("1E+306i")',
	])('returns native #NUM! for %s', (formula) => expect(calc(formula)).toEqual(E.NUM));

	it.each([
		['IMEXP("134217727i")', -0.293388403557722, -0.955993328772671, 'i'],
		['IMEXP("-134217727i")', -0.293388403557722, 0.955993328772671, 'i'],
		['IMEXP("1+134217727i")', -0.797512366071564, -2.59865929373082, 'i'],
		['IMEXP("1-134217727i")', -0.797512366071564, 2.59865929373082, 'i'],
		['IMEXP("-1+134217727j")', -0.107931561946996, -0.351690291552517, 'j'],
	] as const)(
		'preserves both coefficients at the inclusive limit for %s',
		(formula, re, im, suffix) => {
			const result = calc(formula);
			if (typeof result !== 'string') throw new Error('Expected a complex result');
			const actual = parseComplex(result);
			expect(actual.re).toBeCloseTo(re, 10);
			expect(actual.im).toBeCloseTo(im, 10);
			expect(actual.suffix).toBe(suffix);
		},
	);

	it.each([
		['IMEXP("-1+134217728i")', '6.61334345850887E+307+6.61334345850887E+307i'],
		['IMEXP("-1-134217728j")', '6.61334345850887E+307+6.61334345850887E+307j'],
		['IMEXP("-2-134217727.000001i")', '2.43291309579106E+307+2.43291309579106E+307i'],
		['IMEXP("-1E-16+134217728i")', '1.79769313486232E+308+1.79769313486232E+308i'],
		['IMEXP("-1E-17+134217728i")', E.NUM],
		['IMEXP("-708.99+134217728i")', '2.20938212144835+2.20938212144835i'],
		['IMEXP("-709+1E+26i")', '0'],
	] as const)('matches Excel beyond the angle boundary for %s', (formula, expected) => {
		expect(calc(formula)).toEqual(expected);
	});
});
