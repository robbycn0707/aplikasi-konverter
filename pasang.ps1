# Bikin shortcut otomatis nyala + shortcut Start Menu, lalu nyalain aplikasinya.
# Copot otomatis nyala: hapus "File Converter.lnk" di folder shell:startup
$py = "$PSScriptRoot\.venv\Scripts\pythonw.exe"
$sh = New-Object -ComObject WScript.Shell
$daftar = @(
    @([Environment]::GetFolderPath('Startup'), ' --diam'),
    @([Environment]::GetFolderPath('Programs'), '')
)
foreach ($d in $daftar) {
    $l = $sh.CreateShortcut((Join-Path $d[0] 'File Converter.lnk'))
    $l.TargetPath = $py
    $l.Arguments = "`"$PSScriptRoot\app.pyw`"" + $d[1]
    $l.WorkingDirectory = $PSScriptRoot
    $l.Description = 'Ubah format file (Ctrl+Alt+K)'
    $l.Save()
    Get-Item $l.FullName | Select-Object FullName, Length
}
# Dites lewat shortcut Startup-nya langsung, sama kayak pas Windows nyala.
Start-Process (Join-Path ([Environment]::GetFolderPath('Startup')) 'File Converter.lnk')
Start-Sleep 4
Get-CimInstance Win32_Process -Filter "Name='pythonw.exe'" | Select-Object ProcessId, CommandLine | Format-List
