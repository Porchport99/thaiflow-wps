$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
try {
    $app = [Runtime.InteropServices.Marshal]::GetActiveObject('KWPS.Application')
    if (!$app.Documents.Count) { throw 'Open a document in WPS Writer first.' }
    if ($app.ActiveDocument.ReadOnly) { throw 'Read-only document' }
    $pset = $app.Selection.Paragraphs
    $done = 0
    for ($i=1; $i -le $pset.Count; $i++) {
        $r = $pset.Item($i).Range
        if ($r.Text -match '[ก-ฮ]') {
            $r.ParagraphFormat.Alignment = 9
            if ($r.ParagraphFormat.Alignment -ne 9) { throw 'Thai Justify unsupported' }
            $done++
        }
    }
    if (!$done) { throw 'ไม่พบข้อความไทยในย่อหน้าที่เลือก' }
} catch {
    [void][Windows.Forms.MessageBox]::Show($_.Exception.Message,'ThaiFlow')
}
