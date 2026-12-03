$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'funcs.ods'
$map = [ordered]@{
 'NORM.DIST'='0.5,0,1,TRUE'; 'NORM.INV'='0.5,0,1'; 'NORM.S.DIST'='0.5,TRUE'; 'NORM.S.INV'='0.5';
 'T.DIST'='1,5,TRUE'; 'T.DIST.2T'='1,5'; 'T.DIST.RT'='1,5'; 'T.INV'='0.5,5'; 'T.INV.2T'='0.5,5'; 'T.TEST'='A1:A2,A1:A2,2,1';
 'CHISQ.DIST'='1,5,TRUE'; 'CHISQ.DIST.RT'='1,5'; 'CHISQ.INV'='0.5,5'; 'CHISQ.INV.RT'='0.5,5'; 'CHISQ.TEST'='A1:A2,A1:A2';
 'F.DIST'='1,5,5,TRUE'; 'F.DIST.RT'='1,5,5'; 'F.INV'='0.5,5,5'; 'F.INV.RT'='0.5,5,5'; 'F.TEST'='A1:A2,A1:A2';
 'BINOM.DIST'='1,5,0.5,TRUE'; 'BINOM.INV'='5,0.5,0.5'; 'GAMMA.DIST'='1,2,3,TRUE'; 'GAMMA.INV'='0.5,2,3'; 'GAMMALN.PRECISE'='2';
 'BETA.DIST'='0.5,2,3,TRUE'; 'BETA.INV'='0.5,2,3'; 'EXPON.DIST'='1,2,TRUE'; 'HYPGEOM.DIST'='1,4,2,10,TRUE'; 'LOGNORM.DIST'='1,0,1,TRUE'; 'LOGNORM.INV'='0.5,0,1';
 'NEGBINOM.DIST'='1,2,0.5,TRUE'; 'POISSON.DIST'='1,2,TRUE'; 'WEIBULL.DIST'='1,2,3,TRUE'; 'CONFIDENCE.NORM'='0.05,1,10'; 'CONFIDENCE.T'='0.05,1,10';
 'COVARIANCE.P'='A1:A2,A1:A2'; 'COVARIANCE.S'='A1:A2,A1:A2'; 'MODE.SNGL'='A1:A2'; 'MODE.MULT'='A1:A2'; 'RANK.EQ'='1,A1:A2'; 'RANK.AVG'='1,A1:A2';
 'PERCENTILE.INC'='A1:A2,0.5'; 'PERCENTILE.EXC'='A1:A2,0.5'; 'QUARTILE.INC'='A1:A2,1'; 'QUARTILE.EXC'='A1:A2,1'; 'PERCENTRANK.INC'='A1:A2,1'; 'PERCENTRANK.EXC'='A1:A2,1';
 'STDEV.S'='A1:A2'; 'STDEV.P'='A1:A2'; 'VAR.S'='A1:A2'; 'VAR.P'='A1:A2'; 'SKEW.P'='A1:A2';
 'CHIDIST'='1,5'; 'CHIINV'='0.5,5'; 'CHITEST'='A1:A2,A1:A2'; 'NORMDIST'='0.5,0,1,TRUE'; 'NORMINV'='0.5,0,1'; 'NORMSDIST'='0.5'; 'NORMSINV'='0.5';
 'TDIST'='1,5,2'; 'TINV'='0.5,5'; 'TTEST'='A1:A2,A1:A2,2,1'; 'FDIST'='1,5,5'; 'FINV'='0.5,5,5'; 'FTEST'='A1:A2,A1:A2'; 'BINOMDIST'='1,5,0.5,TRUE'; 'CRITBINOM'='5,0.5,0.5';
 'GAMMADIST'='1,2,3,TRUE'; 'GAMMAINV'='0.5,2,3'; 'GAMMALN'='2'; 'BETADIST'='0.5,2,3'; 'BETAINV'='0.5,2,3'; 'EXPONDIST'='1,2,TRUE'; 'HYPGEOMDIST'='1,4,2,10'; 'LOGNORMDIST'='1,0,1'; 'LOGINV'='0.5,0,1';
 'NEGBINOMDIST'='1,2,0.5'; 'POISSON'='1,2,TRUE'; 'WEIBULL'='1,2,3,TRUE'; 'CONFIDENCE'='0.05,1,10'; 'COVAR'='A1:A2,A1:A2'; 'MODE'='A1:A2'; 'RANK'='1,A1:A2';
 'PERCENTILE'='A1:A2,0.5'; 'QUARTILE'='A1:A2,1'; 'PERCENTRANK'='A1:A2,1'; 'STDEV'='A1:A2'; 'STDEVP'='A1:A2'; 'VAR'='A1:A2'; 'VARP'='A1:A2'; 'ZTEST'='A1:A2,1'; 'Z.TEST'='A1:A2,1';
 'FORMULATEXT'='A1'; 'ISFORMULA'='A1'; 'IFNA'='A1,2'; 'XOR'='TRUE,FALSE'; 'DAYS'='A2,A1'; 'ISOWEEKNUM'='A1'; 'BASE'='7,2'; 'GAMMA'='2'; 'GAUSS'='0.5'; 'PHI'='0.5';
 'CEILING.MATH'='1.2'; 'FLOOR.MATH'='1.2'; 'CEILING.PRECISE'='1.2'; 'FLOOR.PRECISE'='1.2'; 'CEILING'='1.2,1'; 'FLOOR'='1.2,1'; 'ISO.CEILING'='1.2'; 'ERF.PRECISE'='1'; 'ERFC.PRECISE'='1'; 'ERF'='1'; 'ERFC'='1';
 'NETWORKDAYS.INTL'='A1,A2'; 'WORKDAY.INTL'='A1,A2'; 'NUMBERVALUE'='"1"'; 'UNICHAR'='65'; 'UNICODE'='"A"'; 'BITAND'='5,3'; 'BITOR'='5,3'; 'BITXOR'='5,3'; 'BITLSHIFT'='5,3'; 'BITRSHIFT'='5,3';
 'ARABIC'='"XII"'; 'DECIMAL'='"11",2'; 'COMBINA'='4,2'; 'PERMUTATIONA'='4,2'; 'SEC'='1'; 'CSC'='1'; 'COT'='1'; 'SECH'='1'; 'CSCH'='1'; 'COTH'='1'; 'ACOT'='1'; 'ACOTH'='2'; 'RRI'='5,1,2'; 'PDURATION'='0.1,1,2';
 'SHEET'='A1'; 'SHEETS'='A1'; 'MUNIT'='2'; 'FORECAST.LINEAR'='1,A1:A2,A1:A2'; 'FORECAST'='1,A1:A2,A1:A2'; 'AGGREGATE'='9,4,A1:A2'; 'CONCAT'='A1,A2'; 'CONCATENATE'='A1,A2';
 'IFS'='TRUE,1'; 'MAXIFS'='A1:A2,A1:A2,1'; 'MINIFS'='A1:A2,A1:A2,1'; 'SWITCH'='1,1,2'; 'TEXTJOIN'='",",TRUE,A1:A2'; 'WEBSERVICE'='"x"'; 'ENCODEURL'='"a"'; 'FILTERXML'='"<a/>","/a"';
 'BINOM.DIST.RANGE'='5,0.5,1'; 'IMCOSH'='"1+i"'; 'IMSINH'='"1+i"'; 'IMTAN'='"1+i"'; 'IMSEC'='"1+i"'; 'IMCSC'='"1+i"'; 'IMCOT'='"1+i"'; 'IMSECH'='"1+i"'; 'IMCSCH'='"1+i"';
 'DAYS360'='A1,A2'; 'EUROCONVERT'='1,"EUR","DEM"'; 'JIS'='"a"'; 'ASC'='"a"'; 'DBCS'='"a"'
}
$excel = New-Object -ComObject Excel.Application
$excel.DisplayAlerts = $false
try {
	$wb = $excel.Workbooks.Add()
	$ws = $wb.Worksheets.Item(1)
	$ws.Range('A1').Value2 = 1; $ws.Range('A2').Value2 = 2
	$r = 1; $log = @()
	foreach ($k in $map.Keys) {
		$ws.Cells.Item($r, 3).Value2 = $k
		try { $ws.Cells.Item($r, 4).Formula = "=$k($($map[$k]))" } catch { try { $ws.Cells.Item($r, 4).Formula2 = "=$k($($map[$k]))" } catch { $log += "FAIL $k" } }
		$r++
	}
	if (Test-Path $out) { Remove-Item $out }
	$wb.SaveAs($out, 60)
	$wb.Close($false)
	$log
} finally { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
