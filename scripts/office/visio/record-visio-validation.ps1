# Native validation part (visio/validation.xml): own Visio instance, no attachment to an open
# document. Two rule sets (one hidden and disabled) with shape, page and document rules, a
# check, and one shape issue marked ignored. Output: validation.vsdx, the drawing the core
# validation test reads (src/core/visio/__fixtures__/validation-native.vsdx).
param([string]$OutputDirectory = (Join-Path $env:TEMP ('visio-validation-' + [guid]::NewGuid())))
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $OutputDirectory | Out-Null
$app = New-Object -ComObject Visio.InvisibleApp
try {
    $document = $app.Documents.Add('')
    $page = $document.Pages.Item(1)
    $labelled = $page.DrawRectangle(1, 1, 2, 2); $labelled.Text = 'A'
    $empty = $page.DrawRectangle(4, 1, 5, 2)
    $page.DrawLine(2, 3, 4, 3) | Out-Null
    $set = $document.Validation.RuleSets.Add('Checks & "Rules"')
    $set.Description = 'Rules <for> tests'
    $set.Name = 'Checks & Rules'
    $rule = $set.Rules.Add('NoText')
    $rule.Category = 'Text'
    $rule.Description = 'Shape has no text'
    $rule.TargetType = 0
    $rule.FilterExpression = 'OneD=FALSE'
    $rule.TestExpression = 'FALSE'
    $pageRule = $set.Rules.Add('PageRule')
    $pageRule.Category = 'Page'
    $pageRule.Description = 'Manual page issue'
    $pageRule.TargetType = 1
    $pageRule.TestExpression = 'TRUE'
    $hidden = $document.Validation.RuleSets.Add('HiddenSet')
    $hidden.RuleSetFlags = 1
    $hidden.Enabled = $false
    $documentRule = $hidden.Rules.Add('Doc'); $documentRule.TargetType = 2; $documentRule.Description = 'doc rule'
    $document.Validation.Validate($set, 0)
    # AddIssue with a page and shape works from PowerShell; page-only and document issues need
    # optional arguments PowerShell cannot omit, so only the shape issue is recorded.
    $rule.AddIssue($page, $empty) | Out-Null
    $document.Validation.Issues.Item(1).Ignored = $true
    $document.Validation.ShowIgnoredIssues = $true
    $document.SaveAs((Join-Path $OutputDirectory 'validation.vsdx'))
} finally {
    if ($document) { $document.Saved = $true; $document.Close() }
    $app.Quit()
}
Write-Output $OutputDirectory
