param([switch]$Remove,[switch]$Test)
$ErrorActionPreference = 'Stop'
$root = Join-Path $env:APPDATA 'Kingsoft\wps\jsaddons'
if ($Test) { $root = Join-Path $env:TEMP ("ThaiFlowTest-" + [guid]::NewGuid()) }
$name = 'thaiflow-wps'
$folder = $name + '_1.0.0'
$dest = Join-Path $root $folder
$file = Join-Path $root 'publish.xml'
[xml]$xml = '<jsplugins/>'
if (Test-Path -LiteralPath $file) {
    $xml.Load($file)
    Copy-Item -LiteralPath $file -Destination "$file.$([guid]::NewGuid()).bak"
}
if ($xml.DocumentElement.Name -ne 'jsplugins') { throw 'Unexpected publish.xml format' }
foreach ($entry in $xml.SelectNodes("/jsplugins/jsplugin[@name='$name' and @type='wps']")) {
    [void]$xml.DocumentElement.RemoveChild($entry)
}
if (!$Remove) {
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    foreach ($asset in 'flow.js','index.html','ribbon.xml') {
        Copy-Item -LiteralPath (Join-Path $PSScriptRoot $asset) -Destination $dest -Force
    }
    $entry = $xml.CreateElement('jsplugin')
    $attrs = @{name=$name; type='wps'; url=$folder; version='1.0.0'; enable='enable_dev'; install='null'; customDomain=''}
    foreach ($key in $attrs.Keys) { $entry.SetAttribute($key,$attrs[$key]) }
    [void]$xml.DocumentElement.AppendChild($entry)
}
if (Test-Path -LiteralPath $root) {
    $tmp = Join-Path $root ("thaiflow-" + [guid]::NewGuid() + ".tmp")
    $xml.Save($tmp)
    if (Test-Path -LiteralPath $file) { [IO.File]::Replace($tmp,$file,"$tmp.bak") }
    else { [IO.File]::Move($tmp,$file) }
}
if ($Test) {
    $xml.Load($file)
    if (!$xml.SelectSingleNode("/jsplugins/jsplugin[@url='$folder']")) { throw 'Test failed' }
}
Write-Host 'Done. Restart WPS Writer to refresh the ribbon.'
