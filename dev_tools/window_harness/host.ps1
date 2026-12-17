# Runs driver.py in pyRevit's IronPython 2.7 engine (Windows PowerShell: .NET Framework, STA). Started by window_harness.py,
# and by ipy_tests.py with -Driver tests.py.
param([string]$Engine, [string]$Parts, [string]$Lib, [string]$Job, [string]$Tmp, [string]$Driver = "driver.py")
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false
try {
    foreach ($d in "Microsoft.Scripting.Metadata", "Microsoft.Scripting", "Microsoft.Dynamic", "IronPython", "IronPython.Modules", "IronPython.Wpf") {
        $p = Join-Path $Engine "pyRevitLabs.$d.dll"
        if (Test-Path $p) { [void][Reflection.Assembly]::LoadFrom($p) }
    }
    Add-Type -AssemblyName PresentationCore, PresentationFramework, WindowsBase, System.Xaml, System.IO.Compression

    # the standard library is a zip inside pyRevit's loader
    $std = Join-Path $Tmp "stdlib"
    $loader = [Reflection.Assembly]::ReflectionOnlyLoadFrom((Join-Path $Engine "pyRevitLoader.dll"))
    $res = $loader.GetManifestResourceNames() | Where-Object { $_ -like "*lib.zip" } | Select-Object -First 1
    if (-not $res) { throw "no Python standard library in pyRevitLoader.dll" }
    $zip = New-Object IO.Compression.ZipArchive ($loader.GetManifestResourceStream($res))
    $root = [IO.Path]::GetFullPath($std) + "\"
    foreach ($en in $zip.Entries) {
        if (-not $en.Name) { continue }
        $to = [IO.Path]::GetFullPath((Join-Path $std $en.FullName))
        if (-not $to.StartsWith($root)) { continue }
        [void][IO.Directory]::CreateDirectory((Split-Path $to))
        $o = [IO.File]::Create($to); $i = $en.Open(); $i.CopyTo($o); $i.Close(); $o.Close()
    }

    $ty = $null
    foreach ($a in [AppDomain]::CurrentDomain.GetAssemblies()) {
        foreach ($n in "pyRevitLabs.IronPython.Hosting.Python", "IronPython.Hosting.Python") { if (-not $ty) { $ty = $a.GetType($n, $false) } }
    }
    if (-not $ty) { throw "no IronPython in $Engine" }
    $opt = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    $opt["Frames"] = $true; $opt["FullFrames"] = $true
    $e = $ty::CreateEngine($opt)
    $paths = New-Object 'System.Collections.Generic.List[string]'
    foreach ($p in $Parts, $Lib, $std) { $paths.Add($p) }
    $e.SetSearchPaths($paths)
    $sc = $e.CreateScope()
    $sc.SetVariable("JOB", $Job)
}
catch { [Console]::WriteLine("FAIL  the engine did not start: $($_.Exception.Message)"); [Environment]::Exit(1) }
try { [void]$e.ExecuteFile((Join-Path $Parts $Driver), $sc) }
catch {
    $x = $_.Exception; while ($x.InnerException) { $x = $x.InnerException }
    [Console]::WriteLine("FAIL  ${Driver}: $($x.GetType().Name): $($x.Message)")
    [Environment]::Exit(1)
}
[Environment]::Exit(0)
