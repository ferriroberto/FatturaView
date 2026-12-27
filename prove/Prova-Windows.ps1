# Prova l'eseguibile con le fatture di esempio. Con -Finestra apre anche l'interfaccia e salva le schermate.
param([Parameter(Mandatory)][string]$Exe, [string]$Uscita = "esito-prove", [switch]$Finestra)
$ErrorActionPreference = "Stop"
$Exe = (Resolve-Path $Exe).Path
$fatture = Join-Path $PSScriptRoot "fatture"
New-Item -ItemType Directory -Force $Uscita | Out-Null
$Uscita = (Resolve-Path $Uscita).Path
$script:errori = 0
function Verifica([string]$cosa, [bool]$ok) {
    if ($ok) { Write-Host "OK      $cosa" } else { Write-Host "ERRORE  $cosa" -ForegroundColor Red; $script:errori++ }
}
function Esegui([string[]]$a) {
    $p = Start-Process $Exe -ArgumentList ($a | ForEach-Object { '"' + $_ + '"' }) -PassThru
    if (-not $p.WaitForExit(240000)) { $p.Kill(); return -1 }
    return $p.ExitCode
}

$e = Join-Path $Uscita "elenco.txt"
Verifica "elenco: codice di uscita" ((Esegui @("--elenco", $e, $fatture)) -eq 0)
$t = Get-Content $e -Encoding utf8
$t | Write-Host
Verifica "11 fatture"              (@($t -match '^FATTURA\t').Count -eq 11)
Verifica "2 file illeggibili"      (@($t -match '^ILLEGGIBILE\trotto').Count -eq 2)
Verifica "1 file ignorato"         ($t -contains "IGNORATI`t1")
Verifica "importo dichiarato"      (@($t -match "\t12/A\t15/03/2026\t.*\t. 1\.220,00\tordinaria").Count -eq 1)
Verifica "importo calcolato"       (@($t -match "\t2\t10/01/2026\t.*Bianchi Anna\t. 61,61\t").Count -eq 1)
Verifica "ISO-8859-1 e namespace"  (@($t -match ("Societ" + [char]0xE0 + " " + [char]0xC0 + "ncora")).Count -eq 1)
Verifica "P7M normale"             (@($t -match "\t77\t").Count -eq 1)
Verifica "P7M blocchi/Base64/doppio" (@($t -match "\t78\t03/04/2026\t").Count -eq 3)
Verifica "semplificata"            (@($t -match "\tS1\t.*12,50\tsemplificata").Count -eq 1)
Verifica "nomi uguali negli ZIP"   (@($t -match "\t50[12]\t").Count -eq 2)
Verifica "allegato PDF con estensione" (@($t -match "^ALLEGATO\tcopia\.pdf\t").Count -eq 1)
Verifica "allegato senza percorso" (@($t -match "^ALLEGATO\tlogo\.png\t").Count -eq 1)
Verifica "allegato compresso"      ($t -contains "ALLEGATO`tnota.txt`t7")

$i = (Get-Item $Exe).VersionInfo
$v = [regex]::Match((Get-Content "$PSScriptRoot\..\FatturaView.cpp" -Raw), 'APP_VERSION L"([\d.]+)"').Groups[1].Value
Verifica "autore nelle proprieta' del programma" ($i.CompanyName -eq "Roberto Ferri" -and $i.LegalCopyright -match "Roberto Ferri")
Verifica "versione nelle proprieta': $($i.FileVersion)" ($i.FileVersion -eq $v -and "$($i.FileMajorPart).$($i.FileMinorPart).$($i.FileBuildPart)" -eq $v)

$pdf = Join-Path $Uscita "fatture di prova.pdf"
Verifica "PDF: codice di uscita"   ((Esegui @("--pdf", $pdf, $fatture)) -eq 0)
Verifica "PDF creato"              ((Test-Path $pdf) -and (Get-Item $pdf).Length -gt 20000)
$chrome = "$env:ProgramFiles\Google\Chrome\Application\chrome.exe"
if (Test-Path $chrome) {
    $env:FATTURAVIEW_BROWSER = $chrome
    $pdf2 = Join-Path $Uscita "con chrome.pdf"
    Verifica "PDF con Chrome al posto di Edge" (((Esegui @("--pdf", $pdf2, $fatture)) -eq 0) -and (Get-Item $pdf2).Length -gt 20000)
}
$env:FATTURAVIEW_BROWSER = "nessuno"
Verifica "PDF senza browser: errore, non blocco" ((Esegui @("--pdf", (Join-Path $Uscita "mai.pdf"), $fatture)) -eq 1)
$env:FATTURAVIEW_BROWSER = $null
Verifica "file inesistente rifiutato" ((Esegui @("--elenco", $e, "C:\non\esiste.xml")) -eq 1)
Verifica "nessun residuo in Temp"  (-not (Get-ChildItem $env:TEMP -Directory -Filter "FatturaView-*"))

if ($Finestra) {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    Add-Type 'using System;using System.Runtime.InteropServices;public class W{[DllImport("user32.dll",CharSet=CharSet.Unicode)]public static extern IntPtr FindWindow(string c,string t);[DllImport("user32.dll")]public static extern bool SetForegroundWindow(IntPtr h);[DllImport("user32.dll")]public static extern bool SetCursorPos(int x,int y);[DllImport("user32.dll")]public static extern void mouse_event(uint f,uint x,uint y,uint d,UIntPtr e);[DllImport("user32.dll")]public static extern bool PostMessage(IntPtr h,uint m,IntPtr w,IntPtr l);[DllImport("user32.dll",CharSet=CharSet.Unicode)]public static extern IntPtr SendMessageTimeout(IntPtr h,uint m,IntPtr w,string l,uint f,uint t,out IntPtr r);[DllImport("user32.dll")]public static extern bool GetWindowRect(IntPtr h,int[] r);}'
    function Foto([string]$n) {
        $r = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
        $b = New-Object System.Drawing.Bitmap $r.Width, $r.Height
        $g = [System.Drawing.Graphics]::FromImage($b); $g.CopyFromScreen(0, 0, 0, 0, $b.Size)
        $b.Save((Join-Path $Uscita "$n.png")); $g.Dispose(); $b.Dispose()
    }
    function Tasti([string]$k, [int]$ms = 1500) { [System.Windows.Forms.SendKeys]::SendWait($k); Start-Sleep -Milliseconds $ms }
    function Clic([int]$x, [int]$y) { [W]::SetCursorPos($x, $y) | Out-Null; [W]::mouse_event(2,0,0,0,[UIntPtr]::Zero); [W]::mouse_event(4,0,0,0,[UIntPtr]::Zero); Start-Sleep -Milliseconds 1200 }

    # Password in chiaro lasciata da una versione precedente
    $cfg = "$env:APPDATA\FatturaView\pdfsign.cfg"; $segreta = 'Prova$1"x'
    New-Item -ItemType Directory -Force (Split-Path $cfg) | Out-Null
    Set-Content $cfg "enabled=0","certPath=C:\x.pfx","certPassword=$segreta","signReason=Prova" -Encoding ascii
    $p = Start-Process $Exe -PassThru; Start-Sleep 5; Foto "1-benvenuto"; $p.CloseMainWindow() | Out-Null; $p.WaitForExit(8000) | Out-Null
    Add-Type -AssemblyName System.Security
    $t = Get-Content $cfg
    $c = (@($t -match '^certPasswordProtetta=.') -replace '^certPasswordProtetta=', '') -join ''
    $d = if ($c) { [Text.Encoding]::Unicode.GetString([Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($c), $null, 'CurrentUser')) }
    Verifica "password della firma cifrata" (($t -join "`n").IndexOf($segreta) -lt 0 -and $d -ceq $segreta)
    Verifica "altre impostazioni conservate" (($t -contains "certPath=C:\x.pfx") -and ($t -contains "signReason=Prova"))
    Remove-Item $cfg
    $p = Start-Process $Exe -ArgumentList "`"$fatture`"" -PassThru; Start-Sleep 6; Foto "2-avviso"
    Tasti "{ENTER}" 1500
    $p.Refresh(); [W]::SetForegroundWindow($p.MainWindowHandle) | Out-Null
    Tasti "^f" 300; Tasti "12/A" 2500; Foto "3-ricerca-allegati"
    Tasti "^a" 300; Tasti "{DEL}" 1500; Tasti "^+a" 1000; Tasti "^1" 2500; Foto "4-spuntate-ministero"
    Tasti "%{RIGHT}" 2000; Tasti "%{RIGHT}" 2500; Foto "5-successiva"
    Tasti "^s" 3000; Foto "6-salva-pdf"
    $dest = Join-Path $Uscita "dalla finestra.pdf"
    [System.Windows.Forms.Clipboard]::SetText($dest); Tasti "^a" 300; Tasti "^v" 700; Tasti "{ENTER}" 1500; Foto "7-avanzamento"
    for ($i = 0; $i -lt 60 -and -not (Test-Path $dest); $i++) { Start-Sleep 1 }
    Start-Sleep 4; Foto "8-pdf-aperto"
    Verifica "PDF dalla finestra" ((Test-Path $dest) -and (Get-Item $dest).Length -gt 20000)
    Get-Process msedge -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep 2
    $p.Refresh(); [W]::SetForegroundWindow($p.MainWindowHandle) | Out-Null; Start-Sleep 1
    Tasti "^p" 12000; Foto "9-stampa"
    Get-Process msedge -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Verifica "programma ancora attivo" (-not $p.HasExited)
    $p.CloseMainWindow() | Out-Null
    Verifica "chiusura regolare" ($p.WaitForExit(10000) -and $p.ExitCode -eq 0)
    if (-not $p.HasExited) { $p.Kill() }

    # Senza browser la stampa passa dalla finestra di Windows
    $env:FATTURAVIEW_BROWSER = "nessuno"
    $p = Start-Process $Exe -ArgumentList "`"$fatture\IT01_a.xml`"" -PassThru; Start-Sleep 6
    $p.Refresh(); [W]::SetForegroundWindow($p.MainWindowHandle) | Out-Null
    Tasti "^p" 6000; Foto "10-stampa-windows"
    Verifica "finestra di stampa di Windows" ([W]::FindWindow("#32770", "Print") -ne [IntPtr]::Zero)
    Tasti "{ESC}" 2000
    Verifica "attivo dopo la stampa annullata" (-not $p.HasExited)
    $p.CloseMainWindow() | Out-Null
    Verifica "chiusura regolare senza browser" ($p.WaitForExit(10000) -and $p.ExitCode -eq 0)
    if (-not $p.HasExited) { $p.Kill() }
    $env:FATTURAVIEW_BROWSER = $null

    # Tema: segue quello di Windows, anche mentre il programma è aperto, oppure la scelta dal menu
    $sistema = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"; $pref = "HKCU:\Software\FatturaElettronicaViewer"
    if (-not (Test-Path $sistema)) { New-Item $sistema -Force | Out-Null }
    $prima = (Get-ItemProperty $sistema).AppsUseLightTheme
    function TemaDiWindows([int]$chiaro) {
        Set-ItemProperty $sistema AppsUseLightTheme $chiaro -Type DWord
        $r = [IntPtr]::Zero
        [W]::SendMessageTimeout([IntPtr]0xFFFF, 0x1A, [IntPtr]::Zero, "ImmersiveColorSet", 2, 3000, [ref]$r) | Out-Null
        Start-Sleep 2
    }
    function Comando([int]$id, [int]$ms = 1500) { [W]::PostMessage($p.MainWindowHandle, 0x111, [IntPtr]$id, [IntPtr]::Zero) | Out-Null; Start-Sleep -Milliseconds $ms }
    # Luminosità media dell'elenco vuoto e della barra di stato
    function Scuro {
        $r = New-Object int[] 4; [W]::GetWindowRect($p.MainWindowHandle, $r) | Out-Null
        $b = New-Object System.Drawing.Bitmap 1, 1; $g = [System.Drawing.Graphics]::FromImage($b)
        $l = foreach ($q in @(@(60, [int](($r[3] - $r[1]) * 0.6)), @(300, ($r[3] - $r[1] - 14)))) {
            $g.CopyFromScreen($r[0] + $q[0], $r[1] + $q[1], 0, 0, $b.Size); $b.GetPixel(0, 0).GetBrightness()
        }
        $g.Dispose(); $b.Dispose()
        Write-Host "        luminosita: $($l -join ' / ')"
        if (($l | Measure-Object -Maximum).Maximum -lt 0.4) { "si" } elseif (($l | Measure-Object -Minimum).Minimum -gt 0.6) { "no" } else { "misto" }
    }
    Remove-ItemProperty $pref Tema -ErrorAction SilentlyContinue
    TemaDiWindows 0
    $p = Start-Process $Exe -PassThru; Start-Sleep 5; $p.Refresh(); [W]::SetForegroundWindow($p.MainWindowHandle) | Out-Null; Start-Sleep 1
    Foto "11-scuro"; Verifica "tema scuro da Windows" ((Scuro) -eq "si")
    Tasti "%v" 700; Tasti "t" 700; Foto "12-scuro-menu"; Tasti "{ESC}{ESC}{ESC}" 500
    Comando 104; Foto "13-scuro-informazioni"; Tasti "{ESC}" 500
    Comando 124; Foto "14-scuro-firma"; Tasti "{ESC}" 500
    Comando 130; Foto "15-scuro-licenza"; Tasti "{ESC}" 500
    TemaDiWindows 1; Foto "16-chiaro"; Verifica "passaggio al chiaro a programma aperto" ((Scuro) -eq "no")
    Comando 160; Verifica "scelta scuro dal menu" (((Scuro) -eq "si") -and (Get-ItemProperty $pref).Tema -eq 2)
    TemaDiWindows 0; Comando 159; Verifica "scelta chiaro con Windows scuro" ((Scuro) -eq "no")
    Comando 158; Verifica "ritorno al tema di sistema" ((Scuro) -eq "si")
    $p.CloseMainWindow() | Out-Null
    Verifica "chiusura regolare con tema scuro" ($p.WaitForExit(10000) -and $p.ExitCode -eq 0)
    $p = Start-Process $Exe -ArgumentList "`"$fatture\IT01_a.xml`" `"$fatture\arch.zip`"" -PassThru; Start-Sleep 6
    Tasti "{ENTER}" 1500; $p.Refresh(); [W]::SetForegroundWindow($p.MainWindowHandle) | Out-Null; Tasti "^+a" 1500; Foto "17-scuro-fatture"
    $p.CloseMainWindow() | Out-Null; if (-not $p.WaitForExit(8000)) { $p.Kill() }
    Remove-ItemProperty $pref Tema -ErrorAction SilentlyContinue
    if ($null -eq $prima) { Remove-ItemProperty $sistema AppsUseLightTheme } else { TemaDiWindows $prima }
}
if ($script:errori) { Write-Host "$($script:errori) prove non riuscite" -ForegroundColor Red; exit 1 }
Write-Host "Tutte le prove riuscite" -ForegroundColor Green
