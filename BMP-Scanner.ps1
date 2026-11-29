# =====================================================================
#  BMP-Scanner.ps1
#  Liest den Honeywell-Scanner im Modus "USB Serial" (COM-Port) aus.
#
#  - Medikationsplan (BMP, Text beginnt mit <MP ...):
#      wird als XML-Datei gespeichert, z. B.
#      P:\BMP\Schade_Gerald_17.12.1962_2026-11-21_15-40-12.xml
#      und zusaetzlich in die Zwischenablage gelegt. Ist P: nicht verbunden,
#      ueber \\linux1\daten\Patientendokumente\BMP (derselbe Ordner),
#      erst wenn beides scheitert in Dokumente\BMP.
#  - QR-Code mit Internetadresse (Radiologie-Zugangscode, z. B. https://rad-dah.mray.app/XXXXXXXX):
#      die Seite wird im Standardbrowser geoeffnet. Ist in Medical Office ein Patient offen
#      (verstecktes MO-Fenster "Erinnerung - [Pat_id] Name, Vorname, Geburtsdatum (Alter)"),
#      wird sein Geburtsdatum aus medoff.patstamm (wser:2020) geholt, in die Zwischenablage gelegt
#      und bei bekannten Portalen (mRay: TTMMJJ, easyRadiology/Helios: TT.MM.JJJJ) eingetippt,
#      sobald der Browser mit der geladenen Seite vorne ist.
#  - Zugangsschreiben (PDF oder Bild) in %userprofile%\Radiologie: jede Minute wird jede neue Datei
#      gelesen (radiologie_lesen.py: QR-Codes und Text), der Patient ueber Vor- und Nachname aus
#      patstamm im Dateinamen bzw. im PDF-Text gesucht (Geburtsdatum im Text grenzt ein), die
#      Portalseite(n) wie beim Scannen geoeffnet und die Datei nach Radiologie\erledigt verschoben.
#      Getippt wird nur bei genau einem passenden Patienten; widersprechen sich Dateiname und
#      PDF-Inhalt, wird nichts getippt.
#  - Alle anderen (kurzen) Barcodes, z. B. PZN auf Packungen:
#      werden wie bisher in das aktive Fenster "getippt".
#
#  - XML-Dateien in P:\BMP, die aelter als 15 Minuten sind, werden
#      jede Minute nach P:\BMP\alt verschoben. Eine von Hand aus alt
#      zurueckgeholte Datei bekommt wieder 15 Minuten (Aenderungsdatum = jetzt).
#
#  - In der Taskleiste eigenes Symbol (Data-Matrix-Code) mit Statuspunkt:
#      gruen = bereit, orange = wartet auf den Scanner; Status auch im Titel.
#
#  Start ueber NVerb (Autostart "NVerb.exe bmpscanner"). Fenster darf minimiert bleiben.
# =====================================================================

param(
    [string]$Port      = "",          # leer = Honeywell-Scanner automatisch suchen
    [string]$Ordner    = "P:\BMP",    # Zielordner fuer die XML-Dateien
    [string]$Netzordner = "\\linux1\daten\Patientendokumente\BMP", # derselbe Ordner ohne Laufwerksbuchstaben, falls P: (noch) nicht verbunden ist
    [bool]  $KurzcodesTippen = $true, # andere Barcodes ins aktive Fenster tippen
    [bool]  $EnterNachKurzcode = $true, # danach Enter senden (wie vorher im Tastaturmodus)
    [int]   $AltNachMinuten = 15,      # XML-Dateien in $Ordner, die aelter sind, nach $Ordner\alt verschieben
    [string]$MoZugangIni = "U:\Programmierung\Dateilesen\Zugang.ini", # Abschnitt [medoff] uid/pwd
    [string]$MoServer  = "wser",
    [int]   $MoPort    = 2020,
    [string]$PortalBrowser = "firefox", # Browser fuer die Portale (firefox, msedge, chrome; leer = Standardbrowser)
    [int]   $PortalWarteSekunden = 45, # so lange auf das Browserfenster mit der Portalseite warten (Kaltstart dauert)
    [int]   $TippVerzoegerungMs = 2500, # danach noch warten, bis das Eingabefeld der Seite da ist
    [bool]  $EnterNachGeburtsdatum = $false, # nach dem Geburtsdatum Enter senden
    [string]$RadiologieOrdner = "$env:USERPROFILE\Radiologie", # dort abgelegte Zugangsschreiben jede Minute abarbeiten
    [int]   $SperrfristMinuten = 60,   # Helios: Hinweis, wenn der Code in dieser Zeit schon benutzt wurde (Sperre durch offenen Download, max. ca. 1 h)
    [string]$GemeinsamerOrdner = "U:\Programmierung\BMP-Scanner" # Netzfassung (NVerb startet eine Kopie aus %APPDATA%): genutzte Codes, Ersatz fuer radiologie_lesen.py
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms
$Latin1 = [System.Text.Encoding]::GetEncoding(28591)   # ISO-8859-1, Byte fuer Byte
$ErsatzOrdner = Join-Path ([Environment]::GetFolderPath("MyDocuments")) "BMP"

function Log($text) { Write-Host ("{0:HH:mm:ss}  {1}" -f (Get-Date), $text) }

# ------------------- Icon und Titel fuer die Taskleiste -------------------
# Eigenes Symbol (Data-Matrix-Code wie auf dem Medikationsplan) mit Statuspunkt:
# gruen = bereit, orange = wartet auf den Scanner. Eigene AppUserModelID, damit
# Windows das Fenster nicht unter dem PowerShell-Symbol zusammenfasst.
# Alles nur Anzeige: geht hier etwas schief, laeuft das Skript normal weiter.
$script:IconOk = $false
$script:Status = ""
$script:Icons = @{}
try {
    Add-Type -AssemblyName System.Drawing
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class BmpFenster {
    [DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    public struct PROPERTYKEY { public Guid fmtid; public uint pid; }
    [StructLayout(LayoutKind.Explicit)]
    public struct PROPVARIANT { [FieldOffset(0)] public ushort vt; [FieldOffset(8)] public IntPtr p; [FieldOffset(12)] public int p2; }
    [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPropertyStore {
        int GetCount(out uint c);
        int GetAt(uint i, out PROPERTYKEY k);
        int GetValue(ref PROPERTYKEY k, out PROPVARIANT v);
        int SetValue(ref PROPERTYKEY k, ref PROPVARIANT v);
        int Commit();
    }
    [DllImport("shell32.dll")] static extern int SHGetPropertyStoreForWindow(IntPtr h, ref Guid riid, [Out, MarshalAs(UnmanagedType.Interface)] out IPropertyStore ps);
    public static void SetzeAppId(IntPtr h, string id) {
        Guid iid = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");
        IPropertyStore ps;
        if (SHGetPropertyStoreForWindow(h, ref iid, out ps) != 0 || ps == null) return;
        PROPERTYKEY k = new PROPERTYKEY();
        k.fmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3"); k.pid = 5; // PKEY_AppUserModel_ID
        PROPVARIANT v = new PROPVARIANT();
        v.vt = 31; // VT_LPWSTR
        v.p = Marshal.StringToCoTaskMemUni(id);
        ps.SetValue(ref k, ref v);
        ps.Commit();
        Marshal.FreeCoTaskMem(v.p);
        Marshal.ReleaseComObject(ps);
    }
    public static void SetzeIcon(IntPtr h, IntPtr klein, IntPtr gross) {
        SendMessage(h, 0x80, (IntPtr)0, klein);  // WM_SETICON, ICON_SMALL
        SendMessage(h, 0x80, (IntPtr)1, gross);  // WM_SETICON, ICON_BIG
    }
}
"@
    $script:Konsole = [BmpFenster]::GetConsoleWindow()
    if ($script:Konsole -ne [IntPtr]::Zero) {
        [BmpFenster]::SetzeAppId($script:Konsole, "Praxis.BMP-Scanner")
        $script:IconOk = $true
    }
} catch { Log "Hinweis: Symbol fuer die Taskleiste nicht moeglich ($($_.Exception.Message))" }

function Erzeuge-Icon([int]$g, [System.Drawing.Color]$farbe) {
    # Data-Matrix-Muster: durchgehende Kante links und unten, Taktmuster oben und rechts
    $muster = @("1010101010",
                "1001101101",
                "1110010100",
                "1011011011",
                "1100110100",
                "1011100111",
                "1101011000",
                "1001110111",
                "1110100100",
                "1111111111")
    $n = if ($g -le 16) { 7 } else { 10 }
    $m = [math]::Floor(($g - 2) / $n)
    $o = [math]::Floor(($g - $n * $m) / 2)
    $bmp = New-Object System.Drawing.Bitmap $g, $g
    $gr = [System.Drawing.Graphics]::FromImage($bmp)
    $gr.Clear([System.Drawing.Color]::White)
    $dunkel = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(20, 40, 90))
    for ($z = 0; $z -lt $n; $z++) {
        # beim kleinen Muster die letzte Zeile (durchgehende Kante) behalten
        $zeile = if ($z -eq $n - 1) { $muster[9] } else { $muster[$z] }
        for ($s = 0; $s -lt $n; $s++) {
            $an = ($s -eq 0) -or ($zeile[$s] -eq [char]'1')
            if ($s -eq $n - 1 -and $z -lt $n - 1) { $an = ($z % 2 -eq 1) }   # Taktmuster rechts
            if ($z -eq 0) { $an = ($s % 2 -eq 0) }                           # Taktmuster oben
            if ($an) { $gr.FillRectangle($dunkel, $o + $s * $m, $o + $z * $m, $m, $m) }
        }
    }
    # Statuspunkt unten rechts mit weissem Rand
    $d = [math]::Round($g * 0.5)
    $gr.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $gr.FillEllipse([System.Drawing.Brushes]::White, $g - $d - 1, $g - $d - 1, $d + 1, $d + 1)
    $punkt = New-Object System.Drawing.SolidBrush $farbe
    $rand = [math]::Max(1, [math]::Round($g / 16))
    $gr.FillEllipse($punkt, $g - $d - 1 + $rand, $g - $d - 1 + $rand, $d + 1 - 2 * $rand, $d + 1 - 2 * $rand)
    $gr.Dispose(); $dunkel.Dispose(); $punkt.Dispose()
    return $bmp.GetHicon()
}

function Setze-Status([string]$status, [string]$text) {
    # nur bei Aenderung, die Hauptschleife ruft das oft auf
    if ($status -eq $script:Status) { return }
    $script:Status = $status
    try { $Host.UI.RawUI.WindowTitle = "BMP-Scanner (nicht schliessen) - $text" } catch {}
    if (-not $script:IconOk) { return }
    try {
        if (-not $script:Icons.ContainsKey($status)) {
            $farbe = if ($status -eq "bereit") { [System.Drawing.Color]::FromArgb(30, 160, 60) }
                     else { [System.Drawing.Color]::FromArgb(235, 140, 0) }
            $script:Icons[$status] = @((Erzeuge-Icon 16 $farbe), (Erzeuge-Icon 32 $farbe))
        }
        [BmpFenster]::SetzeIcon($script:Konsole, $script:Icons[$status][0], $script:Icons[$status][1])
    } catch {}
}

function Finde-ScannerPort {
    if ($Port -ne "") { return $Port }
    # Honeywell hat die USB-Hersteller-ID 0C2E
    $geraete = Get-CimInstance Win32_PnPEntity -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '\((COM\d+)\)' -and
                       ($_.PNPDeviceID -match 'VID_0C2E' -or $_.Name -match 'Honeywell') }
    foreach ($g in $geraete) {
        if ($g.Name -match '\((COM\d+)\)') { return $Matches[1] }
    }
    return $null
}

function Bereinige-Dateiname([string]$s) {
    $s = [System.Net.WebUtility]::HtmlDecode($s)
    foreach ($c in [System.IO.Path]::GetInvalidFileNameChars()) { $s = $s.Replace([string]$c, "") }
    return ($s.Trim() -replace '\s+', ' ')
}

function Attribut([string]$tag, [string]$name) {
    if ($tag -match ('\s' + $name + '="([^"]*)"')) { return $Matches[1] }
    return ""
}

function Speichere-BMP([string]$xml) {
    # Patientendaten aus <P ... g="Vorname" f="Nachname" b="JJJJMMTT" ...>
    $pTag = ""
    if ($xml -match '<P\s[^>]*>') { $pTag = $Matches[0] }
    $vorname  = Bereinige-Dateiname (Attribut $pTag "g")
    $nachname = Bereinige-Dateiname (Attribut $pTag "f")
    $geb      = Attribut $pTag "b"
    if ($geb -match '^(\d{4})(\d{2})(\d{2})$') { $geb = "$($Matches[3]).$($Matches[2]).$($Matches[1])" }
    $geb = Bereinige-Dateiname $geb
    if ($nachname -eq "") { $nachname = "Unbekannt" }

    # mehrseitiger Plan: <MP ... a="Blatt" z="Blattzahl">
    $mpTag = ""
    if ($xml -match '<MP\s[^>]*>') { $mpTag = $Matches[0] }
    $blatt = Attribut $mpTag "a"; $von = Attribut $mpTag "z"
    $blattTeil = ""
    if ($blatt -ne "" -and $von -ne "" -and $von -ne "1") { $blattTeil = "_Blatt$($blatt)von$($von)" }

    $teile = @($nachname)
    if ($vorname -ne "") { $teile += $vorname }
    if ($geb -ne "")     { $teile += $geb }
    $name = ($teile -join "_") + $blattTeil + "_" + (Get-Date -Format "yyyy-MM-dd_HH-mm-ss") + ".xml"

    # erst P:\BMP, dann derselbe Ordner ueber \\linux1 (P: evtl. nicht verbunden), zuletzt lokal
    $datei = $null
    foreach ($ziel in @($Ordner, $Netzordner)) {
        if ($datei -or [string]::IsNullOrEmpty($ziel)) { continue }
        try {
            if (-not (Test-Path $ziel)) { New-Item -ItemType Directory -Path $ziel -Force | Out-Null }
            $d = Join-Path $ziel $name
            [System.IO.File]::WriteAllBytes($d, $Latin1.GetBytes($xml))
            $datei = $d
            if ($ziel -ne $Ordner) { Log "Hinweis: $Ordner nicht erreichbar, ueber $ziel gespeichert." }
        } catch {}
    }
    if (-not $datei) {
        if (-not (Test-Path $ErsatzOrdner)) { New-Item -ItemType Directory -Path $ErsatzOrdner -Force | Out-Null }
        $datei = Join-Path $ErsatzOrdner $name
        [System.IO.File]::WriteAllBytes($datei, $Latin1.GetBytes($xml))
        Log "ACHTUNG: $Ordner und $Netzordner nicht erreichbar, lokal gespeichert!"
        [console]::Beep(400, 600)
    }
    try { Set-Clipboard -Value $xml } catch {}
    [console]::Beep(1200, 120); [console]::Beep(1600, 120)
    Log "Medikationsplan gespeichert: $datei"
}

function Aufraeumen {
    # hoechstens einmal pro Minute
    if (((Get-Date) - $script:letztesAufraeumen).TotalSeconds -lt 60) { return }
    $script:letztesAufraeumen = Get-Date
    try {
        # P:\BMP, sonst derselbe Ordner ueber \\linux1
        $basis = @($Ordner, $Netzordner) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
        if (-not $basis) { return }
        $grenze = (Get-Date).AddMinutes(-$AltNachMinuten)
        $dateien = @(Get-ChildItem -Path $basis -Filter *.xml -File -ErrorAction SilentlyContinue)
        $alte = @($dateien | Where-Object { $_.LastWriteTime -lt $grenze })
        $altOrdner = Join-Path $basis "alt"
        foreach ($f in $alte) {
            if ($null -ne $script:bekannt -and -not $script:bekannt.Contains($f.Name)) {
                # neu aufgetaucht, aber schon alt: von Hand aus alt zurueckgeholt. Aenderungsdatum auf
                # jetzt setzen, damit sie wieder 15 Minuten in P:\BMP bleibt (und als frisch gilt)
                try { $f.LastWriteTime = Get-Date; Log "Aus alt zurueckgeholt, bleibt $AltNachMinuten Minuten: $($f.Name)" } catch {}
                continue
            }
            if (-not (Test-Path $altOrdner)) { New-Item -ItemType Directory -Path $altOrdner -Force | Out-Null }
            # laeuft auf mehreren PCs gleichzeitig: Fehler (Datei schon verschoben) einfach ignorieren
            try { Move-Item -LiteralPath $f.FullName -Destination $altOrdner -Force -ErrorAction Stop
                  Log "Nach alt verschoben: $($f.Name)" } catch {}
        }
        # Dateinamen merken, die jetzt in P:\BMP liegen; beim ersten Durchlauf nach dem Start ist
        # $script:bekannt noch leer, dann werden alte Dateien ganz normal verschoben
        $script:bekannt = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($f in @(Get-ChildItem -Path $basis -Filter *.xml -File -ErrorAction SilentlyContinue)) { [void]$script:bekannt.Add($f.Name) }
    } catch {}
}

function Tippe-Text([string]$text, [bool]$enter = $EnterNachKurzcode) {
    # Sonderzeichen fuer SendKeys maskieren
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $text.ToCharArray()) {
        if ('+^%~(){}[]'.Contains([string]$ch)) { [void]$sb.Append('{' + $ch + '}') }
        else { [void]$sb.Append($ch) }
    }
    if ($enter) { [void]$sb.Append('{ENTER}') }
    [System.Windows.Forms.SendKeys]::SendWait($sb.ToString())
}

# ------------------- Radiologie-Portale (QR-Code mit Internetadresse) -------------------
# Format = wie das Portal das Geburtsdatum erwartet; Titel = Teil des Seitentitels (leer = egal).
# Portale, die hier fehlen, werden nur geoeffnet (Geburtsdatum liegt trotzdem in der Zwischenablage).
$Portale = @(
    @{ Muster = '^https?://[^/]*\.mray\.app/';                 Format = 'ddMMyy';     Titel = 'mRay' },
    @{ Muster = '^https?://([^/]*\.)?easyradiology\.(net|de)/'; Format = 'dd.MM.yyyy'; Titel = 'easyRadiology' },
    # Helios: Code gesperrt, solange ein angeforderter Download nicht abgeholt ist (laut linux1, hoechstens ca. 1 h) -> Hinweis
    @{ Muster = '^https?://bilder\.helios-gesundheit\.de/';    Format = 'dd.MM.yyyy'; Titel = ''; Sperrfrist = $true },
    # Phoenix-PACS: Token-Link fuehrt direkt zur Geburtsdatumsabfrage (laut linux1)
    @{ Muster = '^https?://[^/]+/pacs/token/';                 Format = 'dd.MM.yyyy'; Titel = '' },
    # RZM portal4med: drei Auswahllisten Tag/Monat/Jahr ohne fuehrende Null (laut linux1, hier ungetestet)
    @{ Muster = 'medavisaccess=';                              Format = 'd.M.yyyy';   Titel = ''; Felder = $true }
)
$Browser = @('firefox', 'msedge', 'chrome', 'brave', 'opera', 'iexplore')
# Nutzungen von Codes mit Sperrfrist, fuer alle PCs und linux1 gemeinsam; nur SHA-1 des Codes, nicht der Code selbst
$GenutzteCodesDatei = Join-Path $(if (Test-Path -LiteralPath $GemeinsamerOrdner) { $GemeinsamerOrdner } else { $PSScriptRoot }) "genutzte-codes.txt"

function Code-Schluessel([string]$url) {
    # SHA-1 des token=-Werts (sonst der ganzen Adresse)
    $s = if ($url -match '[?&]token=([^&#]+)') { $Matches[1] } else { $url }
    $sha = [System.Security.Cryptography.SHA1]::Create()
    try { return [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($s))).Replace("-", "") } finally { $sha.Dispose() }
}

function Code-SchonGenutzt([string]$schluessel) {
    # letzte Nutzung als @{Zeit=[datetime]; PC=...} oder $null; Zeilen: "SCHLUESSEL<Tab>JJJJ-MM-TT HH:mm<Tab>PC"
    # (auch linux1 haengt dort nach jeder Helios-Anmeldung an)
    if (-not (Test-Path -LiteralPath $GenutzteCodesDatei)) { return $null }
    $letzte = $null
    foreach ($z in [IO.File]::ReadAllLines($GenutzteCodesDatei)) {
        $t = $z.Split("`t")
        if ($t.Count -lt 2 -or $t[0] -ne $schluessel) { continue }
        $zeit = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($t[1].Trim(), 'yyyy-MM-dd HH:mm', [Globalization.CultureInfo]::InvariantCulture, 'None', [ref]$zeit)) { continue }
        if (-not $letzte -or $zeit -gt $letzte.Zeit) { $letzte = @{ Zeit = $zeit; PC = $(if ($t.Count -ge 3) { $t[2].Trim() } else { "?" }) } }
    }
    return $letzte
}

function Code-Merken([string]$schluessel) {
    try { [IO.File]::AppendAllText($GenutzteCodesDatei, ("{0}`t{1:yyyy-MM-dd HH:mm}`t{2}`r`n" -f $schluessel, (Get-Date), $env:COMPUTERNAME)) }
    catch { Log "Hinweis: $GenutzteCodesDatei nicht beschreibbar ($($_.Exception.Message))" }
}

$script:FensterOk = $false
try {
    Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class BmpWin {
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int cmd);
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool BringWindowToTop(IntPtr h);
    [DllImport("user32.dll")] static extern bool AttachThreadInput(uint a, uint b, bool an);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint cmd);
    [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    public static string Titel(IntPtr h) { StringBuilder t = new StringBuilder(512); GetWindowText(h, t, 512); return t.ToString(); }
    public static uint ProzessId(IntPtr h) { uint p; GetWindowThreadProcessId(h, out p); return p; }
    // sichtbare Hauptfenster (ohne Besitzer, mit Titel) der angegebenen Prozesse
    public static List<IntPtr> Hauptfenster(uint[] pids) {
        List<IntPtr> r = new List<IntPtr>();
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            if (!IsWindowVisible(h) || GetWindow(h, 4) != IntPtr.Zero) return true;   // GW_OWNER
            uint p; GetWindowThreadProcessId(h, out p);
            if (Array.IndexOf(pids, p) >= 0 && Titel(h).Length > 0) r.Add(h);
            return true;
        }, IntPtr.Zero);
        return r;
    }
    // Fenster gegen die Vordergrundsperre von Windows nach vorne holen
    public static bool NachVorne(IntPtr h) {
        if (IsIconic(h)) ShowWindow(h, 9);   // SW_RESTORE
        uint ich = GetCurrentThreadId(), p;
        for (int i = 0; i < 5; i++) {
            if (GetForegroundWindow() == h) return true;
            uint vg = GetWindowThreadProcessId(GetForegroundWindow(), out p);
            keybd_event(0x87, 0, 0, UIntPtr.Zero); keybd_event(0x87, 0, 2, UIntPtr.Zero);   // F24 (unbelegt): letzte Eingabe kommt von uns, hebt die Sperre auf
            if (vg != 0 && vg != ich) AttachThreadInput(ich, vg, true);
            BringWindowToTop(h); SetForegroundWindow(h);
            if (vg != 0 && vg != ich) AttachThreadInput(ich, vg, false);
            System.Threading.Thread.Sleep(200);
        }
        return GetForegroundWindow() == h;
    }
    // Titel aller Fenster einer Klasse (auch versteckte), z. B. TFrmErinnerung von Medical Office
    public static List<string> TitelDerKlasse(string klasse) {
        List<string> r = new List<string>();
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            StringBuilder k = new StringBuilder(64);
            if (GetClassName(h, k, 64) > 0 && k.ToString() == klasse) r.Add(Titel(h));
            return true;
        }, IntPtr.Zero);
        return r;
    }
}
"@
    $script:FensterOk = $true
} catch { Log "Hinweis: Fensterabfrage nicht moeglich, Geburtsdatum wird nicht eingetippt ($($_.Exception.Message))" }

function MO-Zugang {
    # [medoff] uid=... pwd=... aus Zugang.ini (wie dateilese / diagnosen_nach_medoffs.py)
    $z = @{}; $abschnitt = ""
    foreach ($l in (Get-Content -LiteralPath $MoZugangIni -Encoding Default -ErrorAction Stop)) {
        if ($l -match '^\s*\[(.+?)\]') { $abschnitt = $Matches[1].ToLower(); continue }
        if ($abschnitt -eq "medoff" -and $l -match '^\s*([^=;#]+?)\s*=\s*(.*)$') { $z[$Matches[1].Trim().ToLower()] = $Matches[2].Trim() }
    }
    return $z
}

function MO-Verbindung {
    # offene ODBC-Verbindung zu medoff (Aufrufer schliesst sie); probiert die ueblichen MySQL-Treiber
    $z = MO-Zugang
    $treiber = @("MySQL ODBC 8.0 Unicode Driver", "MySQL ODBC 5.3 Unicode Driver", "MySQL ODBC 8.0 ANSI Driver",
                 "MySQL ODBC 5.3 ANSI Driver", "MariaDB ODBC 3.1 Driver")
    if ($script:MoTreiber) { $treiber = @($script:MoTreiber) + $treiber }
    foreach ($tr in $treiber) {
        $c = New-Object System.Data.Odbc.OdbcConnection ("DRIVER={$tr};server=$MoServer;port=$MoPort;database=medoff;uid=$($z['uid']);pwd=$($z['pwd']);option=0;")
        $c.ConnectionTimeout = 3
        try { $c.Open(); $script:MoTreiber = $tr; return $c } catch { $c.Dispose() }   # Treiber fehlt oder Server nicht erreichbar
    }
    throw "keine Verbindung zu medoff auf ${MoServer}:$MoPort"
}

function MO-Datum([string]$s) {
    # FGeburtsdatum "JJJJMMTT" -> [datetime] oder $null
    if ($s -match '^(\d{4})(\d{2})(\d{2})$') { try { return (Get-Date -Year $Matches[1] -Month $Matches[2] -Day $Matches[3]).Date } catch {} }
    return $null
}

function MO-Geburtsdatum([int]$patId) {
    # liefert @{Geb=[datetime]; Name="..."} aus medoff.patstamm, sonst $null
    $c = MO-Verbindung
    try {
        $cmd = $c.CreateCommand()
        $cmd.CommandText = "SELECT FGeburtsdatum, FNachname, FVorname FROM patstamm WHERE FSurogat=?"
        [void]$cmd.Parameters.AddWithValue("id", $patId)
        $r = $cmd.ExecuteReader()
        if ($r.Read()) {
            $geb = MO-Datum "$($r.GetValue(0))"
            if ($geb) { return @{ Geb = $geb; Name = "$($r.GetValue(1)), $($r.GetValue(2))" } }
        }
        return $null
    } finally { $c.Close(); $c.Dispose() }
}

function MO-OffeneId {
    # Pat_id des in Medical Office offenen Patienten (s. MO-OffenerPatient), 0 = keiner/unklar
    if (-not $script:FensterOk) { return 0 }
    $ids = @([BmpWin]::TitelDerKlasse("TFrmErinnerung") | Where-Object { $_ -match '\[(\d+)\]' } | ForEach-Object { [int]([regex]::Match($_, '\[(\d+)\]').Groups[1].Value) } | Select-Object -Unique)
    if ($ids.Count -eq 1) { return $ids[0] }
    return 0
}

function MO-OffenerPatient {
    # Patient, der in Medical Office gerade offen ist (wie MOOffenePatId in dateilese, Maus.bas):
    # verstecktes Fenster "Erinnerung - [<Pat_id>] Name, Vorname, TT.MM.JJJJ (Alter)", Klasse TFrmErinnerung.
    # Rueckgabe @{Id; Name; Geb; Quelle} oder $null (kein oder kein eindeutiger Patient)
    if (-not $script:FensterOk) { return $null }
    $pats = @{}
    foreach ($t in [BmpWin]::TitelDerKlasse("TFrmErinnerung")) {
        if ($t -match '\[(\d+)\]\s*(.*)$') { $pats[[int]$Matches[1]] = $Matches[2] }
    }
    if ($pats.Count -eq 0) { Log "In Medical Office ist kein Patient offen."; return $null }
    if ($pats.Count -gt 1) { Log "In Medical Office sind mehrere Patienten offen ($($pats.Keys -join ', ')) - Geburtsdatum unklar."; return $null }
    $id = @($pats.Keys)[0]; $rest = $pats[$id]
    $p = @{ Id = $id; Name = ($rest -replace ',?\s*\d{1,2}\.\d{1,2}\.\d{4}.*$', '').Trim(); Geb = $null; Quelle = "MO-Fenster" }
    if ($rest -match '(\d{1,2})\.(\d{1,2})\.(\d{4})') { try { $p.Geb = (Get-Date -Year $Matches[3] -Month $Matches[2] -Day $Matches[1]).Date } catch {} }
    # patstamm ist aktueller als der Fenstertitel
    try {
        $db = MO-Geburtsdatum $id
        if ($db) {
            if ($p.Geb -and $p.Geb -ne $db.Geb) { Log "Hinweis: Geburtsdatum im MO-Fenster ($('{0:dd.MM.yyyy}' -f $p.Geb)) weicht von patstamm ab, nehme patstamm." }
            $p.Geb = $db.Geb; $p.Name = $db.Name; $p.Quelle = "patstamm"
        }
    } catch { Log "Hinweis: patstamm nicht lesbar ($($_.Exception.Message)), nehme Geburtsdatum aus dem MO-Fenster." }
    if (-not $p.Geb) { Log "Geburtsdatum von Pat. $id nicht gefunden."; return $null }
    return $p
}

function Browser-Exe {
    # Pfad zu $PortalBrowser, $null = Standardbrowser verwenden
    if ([string]::IsNullOrEmpty($PortalBrowser)) { return $null }
    # ProgramW6432 = echtes "C:\Program Files" auch im 32-bit-PowerShell (dort zeigt ProgramFiles auf x86)
    $pf64 = if ($env:ProgramW6432) { $env:ProgramW6432 } else { $env:ProgramFiles }
    $pf32 = ${env:ProgramFiles(x86)}
    $kandidaten = @{
        firefox = @("$pf64\Mozilla Firefox\firefox.exe", "$pf32\Mozilla Firefox\firefox.exe")
        msedge  = @("$pf32\Microsoft\Edge\Application\msedge.exe", "$pf64\Microsoft\Edge\Application\msedge.exe")
        chrome  = @("$pf64\Google\Chrome\Application\chrome.exe", "$pf32\Google\Chrome\Application\chrome.exe")
    }[$PortalBrowser.ToLower()]
    foreach ($k in @($kandidaten)) { if ($k -and (Test-Path -LiteralPath $k)) { return $k } }
    return $null
}

function Browserfenster {
    # @{ Handle = Titel } aller sichtbaren Browser-Hauptfenster
    # nur der gewaehlte Browser, sonst koennte ein altes Portalfenster in einem anderen Browser gelten
    $namen = if (Browser-Exe) { @($PortalBrowser) } else { $Browser }
    $pids = [uint32[]]@(Get-Process -Name $namen -ErrorAction SilentlyContinue | ForEach-Object { [uint32]$_.Id })
    $r = @{}
    if ($pids.Count -gt 0) { foreach ($h in [BmpWin]::Hauptfenster($pids)) { $r[$h] = [BmpWin]::Titel($h) } }
    return $r
}

function Warte-AufBrowser([string]$titel, [hashtable]$vorher) {
    # sucht das Browserfenster mit der neuen Portalseite: Titel enthaelt $titel (bei leerem $titel:
    # Titel hat sich seit $vorher geaendert), aendert sich 1 s nicht mehr (Seite geladen);
    # holt es nach vorne. Rueckgabe Fensterhandle oder 0
    $ende = (Get-Date).AddSeconds($PortalWarteSekunden)
    Start-Sleep -Milliseconds 1500   # sonst gilt evtl. noch der alte Tab
    $kand = [IntPtr]::Zero; $letzter = $null; $seit = Get-Date
    while ((Get-Date) -lt $ende) {
        $fenster = Browserfenster
        # das Fenster im Vordergrund zuerst pruefen, falls der Browser schon vorne ist
        $vg = [BmpWin]::GetForegroundWindow()
        $reihe = @($fenster.Keys | Sort-Object { if ($_ -eq $vg) { 0 } else { 1 } })
        $h = [IntPtr]::Zero
        foreach ($f in $reihe) {
            $t = $fenster[$f]
            if ($t -match 'Neuer Tab|New Tab|Startseite|Laden|Loading') { continue }
            if ($titel -ne "") { if ($t -like "*$titel*") { $h = $f; break } }
            elseif (-not $vorher.ContainsKey($f) -or $vorher[$f] -ne $t) { $h = $f; break }
        }
        if ($h -ne [IntPtr]::Zero) {
            $t = $fenster[$h]
            if ($h -ne $kand -or $t -ne $letzter) { $kand = $h; $letzter = $t; $seit = Get-Date }
            elseif (((Get-Date) - $seit).TotalMilliseconds -ge 1000) {
                if ([BmpWin]::NachVorne($h)) { return $h }
                Log "Browserfenster laesst sich nicht nach vorne holen."; return [IntPtr]::Zero
            }
        }
        Start-Sleep -Milliseconds 200
    }
    return [IntPtr]::Zero
}

function Oeffne-Portal([string]$url, [bool]$patAusMO = $true, $pat = $null) {
    # $patAusMO: Patient = der in Medical Office offene (Scanner); sonst $pat (aus einer Datei, evtl. $null)
    # denselben Code nicht mehrfach oeffnen (z. B. Scanner im Staender)
    if ($url -eq $script:letzteUrl -and ((Get-Date) - $script:letzteUrlZeit).TotalSeconds -lt 10) {
        Log "Gleicher QR-Code erneut gelesen - ignoriert."; return
    }
    $script:letzteUrl = $url; $script:letzteUrlZeit = Get-Date
    $portal = $Portale | Where-Object { $url -match $_.Muster } | Select-Object -First 1
    $kuerzlich = $null   # letzte Nutzung innerhalb der Sperrfrist (nur fuer einen Hinweis, getippt wird trotzdem)
    if ($portal -and $portal.Sperrfrist) {
        try {
            $schl = Code-Schluessel $url
            $letzte = Code-SchonGenutzt $schl
            if ($letzte -and ((Get-Date) - $letzte.Zeit).TotalMinutes -lt $SperrfristMinuten) { $kuerzlich = $letzte }
            Code-Merken $schl
        } catch { Log "Hinweis: Liste genutzter Codes nicht lesbar ($($_.Exception.Message))" }
    }
    if ($patAusMO) {
        try { $pat = MO-OffenerPatient } catch { Log "Hinweis: Patient aus MO nicht ermittelbar ($($_.Exception.Message))" }
    }

    $vorher = @{}
    if ($script:FensterOk) { try { $vorher = Browserfenster } catch {} }
    $exe = Browser-Exe
    if ($exe) {
        $arg = if ($PortalBrowser -eq "firefox") { @("-new-tab", $url) } else { @($url) }
        Start-Process -FilePath $exe -ArgumentList $arg
    } else { Start-Process $url }
    [console]::Beep(1000, 100)
    Log "Portal geoeffnet: $url"
    if (-not $pat) { [console]::Beep(500, 300); Log "Geburtsdatum bitte selbst eingeben."; return }

    $fmt = if ($portal) { $portal.Format } else { 'ddMMyy' }
    $geb = $pat.Geb.ToString($fmt)
    try { Set-Clipboard -Value $geb } catch {}
    Log "Patient $($pat.Id) $($pat.Name), geb. $('{0:dd.MM.yyyy}' -f $pat.Geb) ($($pat.Quelle)) - in der Zwischenablage: $geb"
    if (-not $portal) { Log "Unbekanntes Portal: nicht eingetippt, ggf. mit Strg+V einfuegen."; return }
    if ($kuerzlich) {
        # laut linux1: gesperrt nur, solange ein angeforderter Download nicht abgeholt wurde (hoechstens ca. 1 h);
        # dann zeigt Helios "Access Denied" statt des Eingabefelds und das Tippen geht ins Leere
        Log ("Hinweis: Code schon um {0:HH:mm} ({1}) benutzt. Zeigt Helios 'Access Denied', wartet dort noch ein nicht abgeholter Download - ab etwa {2:HH:mm} erneut scannen." -f $kuerzlich.Zeit, $kuerzlich.PC, $kuerzlich.Zeit.AddMinutes($SperrfristMinuten))
    }
    if (-not $script:FensterOk) { return }

    $h = Warte-AufBrowser $portal.Titel $vorher
    if ($h -eq [IntPtr]::Zero) { [console]::Beep(500, 300); Log "Browser mit der Portalseite nicht gefunden - nicht eingetippt, ggf. mit Strg+V einfuegen."; return }
    Start-Sleep -Milliseconds $TippVerzoegerungMs
    # falls zwischendurch ein anderes Fenster nach vorne kam, noch einmal holen
    if ([BmpWin]::GetForegroundWindow() -ne $h -and -not [BmpWin]::NachVorne($h)) {
        [console]::Beep(500, 300); Log "Anderes Fenster vorne - nicht eingetippt, ggf. mit Strg+V einfuegen."; return
    }
    if ($portal.Felder) {
        # Auswahllisten: Tag, Tab, Monat, Tab, Jahr (Firefox waehlt per Tipp-Suche)
        $teile = $geb.Split('.')
        for ($i = 0; $i -lt $teile.Count; $i++) {
            if ($i -gt 0) { [System.Windows.Forms.SendKeys]::SendWait('{TAB}'); Start-Sleep -Milliseconds 300 }
            Tippe-Text $teile[$i] $false
            Start-Sleep -Milliseconds 300
        }
        if ($EnterNachGeburtsdatum) { [System.Windows.Forms.SendKeys]::SendWait('{ENTER}') }
    } else { Tippe-Text $geb $EnterNachGeburtsdatum }
    [console]::Beep(1400, 100)
    Log "Geburtsdatum eingetippt."
}

# ------------------- Zugangsschreiben im Ordner %userprofile%\Radiologie -------------------
$DokOrdner = "P:\dok"   # Patientendokumente, Unterordner = Pat_id (FSurogat)
$ZugangsMuster = @(   # Adressen, die wirklich zu Bildern/Befunden fuehren (nicht Hilfe- oder Startseiten)
    '\.mray\.app/[A-Za-z0-9]{6,}',
    'easyradiology\.(net|de)/(ViewCode/|ViewExam#|[^/]+#)',
    'easyradiology\.(net|de)/wallet/',
    'helios-gesundheit\.de/.*token=',
    'medavisaccess=',
    '/pacs/token/'
)

Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Globalization;
using System.Collections.Generic;
public class BmpPat {
    public int Id; public string[] NN; public string VN; public string GebStr; public string Name;
}
public static class BmpNamen {
    // klein, Umlaute als ae/oe/ue (MO speichert z. B. "Guenther"), sz als ss, sonstige Akzente weg
    public static string Norm(string s) {
        s = (s ?? "").ToLowerInvariant().Replace(((char)0xE4).ToString(), "ae").Replace(((char)0xF6).ToString(), "oe").Replace(((char)0xFC).ToString(), "ue").Replace(((char)0xDF).ToString(), "ss")
            .Normalize(NormalizationForm.FormD);
        StringBuilder sb = new StringBuilder(s.Length);
        foreach (char c in s) if (CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark) sb.Append(c);
        return sb.ToString();
    }
    public static string[] Woerter(string s) {
        List<string> r = new List<string>(); StringBuilder w = new StringBuilder();
        foreach (char c in Norm(s)) { if (char.IsLetter(c)) w.Append(c); else if (w.Length > 0) { r.Add(w.ToString()); w.Clear(); } }
        if (w.Length > 0) r.Add(w.ToString());
        return r.ToArray();
    }
    static readonly string[] Titel = { "dr", "med", "prof", "dipl", "pd", "kollege", "kollegin", "fachaerztin", "fachaerzt", "facharzt" };
    static readonly string[] Praxiswort = { "praxis", "arzt", "aerzt", "diabetolog", "allgemeinmedizin", "internist" };
    static bool IstPraxiswort(string s) { foreach (string p in Praxiswort) if (s.Contains(p)) return true; return false; }
    // Arzt statt Patient: Titel direkt davor (bis 3 Woerter), oder Praxis-/Arzt-Wort bis 3 Woerter davor
    // oder danach (Briefkopf "Diabetologische Gemeinschaftspraxis ... Gerald Schade Diabetologie")
    static bool Arzt(string[] w, int start, int ende) {
        for (int i = start - 1; i >= 0 && i >= start - 3; i--) if (Array.IndexOf(Titel, w[i]) >= 0 || IstPraxiswort(w[i])) return true;
        for (int i = ende + 1; i < w.Length && i <= ende + 3; i++) if (IstPraxiswort(w[i])) return true;
        return false;
    }
    public static List<BmpPat> Liste = new List<BmpPat>();
    public static void Neu() { Liste = new List<BmpPat>(); }
    public static void Add(int id, string nn, string vn, string geb) {
        string[] n = Woerter(nn), v = Woerter(vn);
        if (n.Length == 0 || v.Length == 0) return;
        BmpPat p = new BmpPat(); p.Id = id; p.NN = n; p.VN = v[0]; p.GebStr = geb ?? ""; p.Name = nn + ", " + vn;
        Liste.Add(p);
    }
    // Patienten, deren Nachname (alle Woerter hintereinander) und erster Vorname im Text dicht beieinander
    // stehen: "Vorname Nachname", "Vorname Zweitname Nachname", "Nachname Vorname", "Nachname, Vorname"
    public static BmpPat[] Finde(string text) {
        string[] w = Woerter(text);
        Dictionary<string, List<int>> pos = new Dictionary<string, List<int>>();
        for (int i = 0; i < w.Length; i++) { List<int> l; if (!pos.TryGetValue(w[i], out l)) { l = new List<int>(); pos[w[i]] = l; } l.Add(i); }
        List<BmpPat> r = new List<BmpPat>();
        foreach (BmpPat p in Liste) {
            List<int> la, lv;
            if (!pos.TryGetValue(p.NN[0], out la) || !pos.TryGetValue(p.VN, out lv)) continue;
            int n = p.NN.Length; bool ok = false;
            foreach (int a in la) {
                bool ganz = true;
                for (int k = 1; k < n; k++) if (a + k >= w.Length || w[a + k] != p.NN[k]) { ganz = false; break; }
                if (!ganz) continue;
                foreach (int v in lv) {
                    if (!((v < a && a - v <= 2) || (v >= a + n && v - (a + n) <= 1))) continue;
                    if (Arzt(w, Math.Min(v, a), Math.Max(v, a + n - 1))) continue;   // "Dr. med. Vorname Nachname" = Arzt, kein Patient
                    ok = true; break;
                }
                if (ok) break;
            }
            if (ok) r.Add(p);
        }
        return r.ToArray();
    }
}
"@

function MO-Patientenliste {
    # alle Patienten in [BmpNamen]::Liste laden, 5 Minuten zwischengespeichert
    if ($script:PatListeZeit -and ((Get-Date) - $script:PatListeZeit).TotalMinutes -lt 5) { return }
    $c = MO-Verbindung
    try {
        $cmd = $c.CreateCommand()
        $cmd.CommandText = "SELECT FSurogat, FNachname, FVorname, FGeburtsdatum FROM patstamm WHERE FNachname<>'' AND FVorname<>''"
        $r = $cmd.ExecuteReader()
        [BmpNamen]::Neu()
        while ($r.Read()) { [BmpNamen]::Add([int]$r.GetValue(0), "$($r.GetValue(1))", "$($r.GetValue(2))", "$($r.GetValue(3))") }
        $script:PatListeZeit = Get-Date
    } finally { $c.Close(); $c.Dispose() }
}

function Finde-Patienten([string]$text) {
    # @(@{Id; Name; Geb}) der im Text genannten Patienten
    $r = @()
    foreach ($p in [BmpNamen]::Finde($text)) { $r += @{ Id = $p.Id; Name = $p.Name; Geb = (MO-Datum $p.GebStr) } }
    return ,$r
}

function Filtere-NachGeburtsdatum($kand, [string]$text) {
    # stehen im Text Daten, die zum Geburtsdatum passen, nur diese Patienten behalten.
    # Formen: 1.2.61, 01.02.1961, 010261, 01021961, 1961-02-01
    if ($kand.Count -le 1) { return ,$kand }
    $daten = @()   # je Fund @(Tag, Monat, Jahr) mit 2- oder 4-stelligem Jahr
    foreach ($m in [regex]::Matches($text, '(?<!\d)(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4}|\d{2})(?!\d)')) { $daten += ,@($m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value) }
    foreach ($m in [regex]::Matches($text, '(?<!\d)(\d{2})(\d{2})(\d{4}|\d{2})(?!\d)'))                 { $daten += ,@($m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value) }
    foreach ($m in [regex]::Matches($text, '(?<!\d)(\d{4})-(\d{1,2})-(\d{1,2})(?!\d)'))                 { $daten += ,@($m.Groups[3].Value, $m.Groups[2].Value, $m.Groups[1].Value) }
    $passend = @($kand | Where-Object {
        $g = $_.Geb
        $g -and @($daten | Where-Object {
            [int]$_[0] -eq $g.Day -and [int]$_[1] -eq $g.Month -and
            ($(if ($_[2].Length -eq 4) { [int]$_[2] -eq $g.Year } else { [int]$_[2] -eq $g.Year % 100 }))
        }).Count -gt 0
    })
    if ($passend.Count -gt 0) { return ,$passend }
    return ,$kand
}

function Hat-Duplikat-InDok([int]$patId, [string]$pfad) {
    # liegt eine inhaltsgleiche Datei schon in P:\dok\<Pat_id>\ ? (erst Groesse, dann SHA-1; nur oberste Ebene)
    if ([string]::IsNullOrEmpty($pfad) -or -not (Test-Path -LiteralPath $pfad)) { return $false }
    $ordner = Join-Path $DokOrdner $patId
    if (-not (Test-Path -LiteralPath $ordner)) { return $false }
    $laenge = (Get-Item -LiteralPath $pfad).Length
    $gleich = @(Get-ChildItem -LiteralPath $ordner -File -ErrorAction SilentlyContinue | Where-Object { $_.Length -eq $laenge })
    if ($gleich.Count -eq 0) { return $false }
    $h = SHA1-Datei $pfad
    foreach ($g in $gleich) { if ((SHA1-Datei $g.FullName) -eq $h) { return $true } }
    return $false
}

function SHA1-Datei([string]$pfad) {
    # ohne Get-FileHash (fehlt je nach Modulpfad)
    $sha = [System.Security.Cryptography.SHA1]::Create()
    $s = [System.IO.File]::OpenRead($pfad)
    try { return [BitConverter]::ToString($sha.ComputeHash($s)) } finally { $s.Dispose(); $sha.Dispose() }
}

function Bestimme-Patient([string]$dateiname, [string]$text, [string]$pfad = "") {
    # Patient aus Dateiname und PDF-Text; $null, wenn keiner, mehrere oder widerspruechlich.
    # Gleichnamige: 1. Geburtsdatum im PDF-Text und/oder Dateinamen (Widerspruch = nichts tippen),
    # 2. gleiche Datei schon in P:\dok\<Pat_id>, 3. der in MO offene Patient, 4. alle mit gleichem Geburtsdatum
    MO-Patientenliste
    $ausName = Finde-Patienten $dateiname
    $ausText = Finde-Patienten $text
    $beschr = { param($k) ($k | ForEach-Object { "$($_.Name) ($($_.Id))" }) -join "; " }
    if ($ausName.Count -gt 0 -and $ausText.Count -gt 0) {
        $kand = @($ausName | Where-Object { $id = $_.Id; @($ausText | Where-Object { $_.Id -eq $id }).Count -gt 0 })
        $quelle = "Dateiname und PDF"
        if ($kand.Count -eq 0) {
            [console]::Beep(500, 300)
            Log "ACHTUNG: Dateiname passt zu $(& $beschr $ausName), PDF-Inhalt zu $(& $beschr $ausText) - nichts getippt!"
            return $null
        }
    } elseif ($ausName.Count -gt 0) { $kand = $ausName; $quelle = "Dateiname" }
    elseif ($ausText.Count -gt 0)   { $kand = $ausText; $quelle = "PDF" }
    else { Log "Kein Patient aus patstamm im Dateinamen oder PDF gefunden."; return $null }
    if ($kand.Count -gt 1) {
        # Geburtsdatum im PDF-Text und im Dateinamen; widersprechen sie sich, nichts tippen
        $kt = Filtere-NachGeburtsdatum $kand $text
        $kn = Filtere-NachGeburtsdatum $kand $dateiname
        $tNeu = $kt.Count -lt $kand.Count; $nNeu = $kn.Count -lt $kand.Count
        if ($tNeu -and $nNeu) {
            $k = @($kt | Where-Object { $id = $_.Id; @($kn | Where-Object { $_.Id -eq $id }).Count -gt 0 })
            if ($k.Count -eq 0) {
                [console]::Beep(500, 300)
                Log "ACHTUNG: Geburtsdatum im PDF passt zu $(& $beschr $kt), im Dateinamen zu $(& $beschr $kn) - nichts getippt!"
                return $null
            }
            $kand = $k; $quelle += ", Geburtsdatum im PDF und Dateinamen"
        } elseif ($tNeu) { $kand = $kt; $quelle += ", Geburtsdatum im PDF" }
        elseif ($nNeu)   { $kand = $kn; $quelle += ", Geburtsdatum im Dateinamen" }
    }
    if ($kand.Count -gt 1) {
        $k = @($kand | Where-Object { try { Hat-Duplikat-InDok $_.Id $pfad } catch { $false } })
        if ($k.Count -ge 1 -and $k.Count -lt $kand.Count) { $kand = $k; $quelle += ", gleiche Datei in $DokOrdner" }
    }
    if ($kand.Count -gt 1) {
        $mo = MO-OffeneId
        $offen = @($kand | Where-Object { $_.Id -eq $mo })
        if ($offen.Count -eq 1) { $kand = $offen; $quelle += ", in MO offen" }
    }
    if ($kand.Count -gt 1) {
        # z. B. Doppelanlage derselben Person: fuers Eintippen zaehlt nur das Geburtsdatum
        $gebs = @($kand | ForEach-Object { if ($_.Geb) { $_.Geb.ToString('yyyyMMdd') } else { '' } } | Select-Object -Unique)
        if ($gebs.Count -ne 1 -or $gebs[0] -eq '') { Log "Mehrere passende Patienten ($quelle): $(& $beschr $kand) - bitte einen davon in MO oeffnen."; return $null }
        $quelle += ", alle mit gleichem Geburtsdatum"
    }
    $wahl = $kand[0]
    if (-not $wahl.Geb) { Log "Kein Geburtsdatum bei $($wahl.Name) ($($wahl.Id))."; return $null }
    return @{ Id = $wahl.Id; Name = $wahl.Name; Geb = $wahl.Geb; Quelle = $quelle }
}

function Zugangs-Adressen($daten) {
    # Adressen aus QR-Codes (zuerst) und Text, die zu Bildern/Befunden fuehren; easyRadiology-Wallet
    # nur, wenn kein ViewCode/ViewExam dabei ist (fuehrt zu denselben Bildern)
    $alle = @(@($daten.qr) + @($daten.text_urls) | Where-Object { $_ -match '^https?://' } | Select-Object -Unique)
    $gut = @($alle | Where-Object { $u = $_; @($ZugangsMuster | Where-Object { $u -match $_ }).Count -gt 0 })
    if (@($gut | Where-Object { $_ -match 'easyradiology\.(net|de)/(ViewCode/|ViewExam#|[^/]+#)' }).Count -gt 0) {
        $gut = @($gut | Where-Object { $_ -notmatch 'easyradiology\.(net|de)/wallet/' })
    }
    if ($gut.Count -eq 0) {
        # unbekanntes Portal: QR-Code-Adressen, die mehr als eine Startseite sind
        $gut = @(@($daten.qr) | Where-Object { $_ -match '^https?://[^/]+/.{6,}' } | Select-Object -Unique)
    }
    return ,$gut
}

function Finde-Python {
    if ($null -ne $script:Python) { return $script:Python }
    $script:Python = ""
    foreach ($n in "python.exe", "py.exe") {
        $c = Get-Command $n -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($c -and $c.Source -notmatch 'WindowsApps') { $script:Python = $c.Source; break }   # WindowsApps = nur Store-Verknuepfung
    }
    if ($script:Python -eq "") { Log "Hinweis: kein Python gefunden - $RadiologieOrdner wird nicht abgearbeitet." }
    return $script:Python
}

function Verarbeite-Radiologieordner {
    # hoechstens einmal pro Minute
    if (((Get-Date) - $script:letzteRadiologie).TotalSeconds -lt 60) { return }
    $script:letzteRadiologie = Get-Date
    if ([string]::IsNullOrEmpty($RadiologieOrdner) -or -not (Test-Path -LiteralPath $RadiologieOrdner)) { return }
    $dateien = @(Get-ChildItem -LiteralPath $RadiologieOrdner -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Extension -match '^\.(pdf|png|jpe?g|tiff?)$' -and $_.LastWriteTime -lt (Get-Date).AddSeconds(-5) } |
        Sort-Object LastWriteTime)
    if ($dateien.Count -eq 0) { return }
    $py = Finde-Python
    if (-not $py) { return }
    $leser = Join-Path $PSScriptRoot "radiologie_lesen.py"   # NVerb kopiert es mit nach %APPDATA%\BMP-Scanner
    if (-not (Test-Path -LiteralPath $leser)) { $leser = Join-Path $GemeinsamerOrdner "radiologie_lesen.py" }
    if (-not (Test-Path -LiteralPath $leser)) { Log "Hinweis: radiologie_lesen.py fehlt - $RadiologieOrdner wird nicht abgearbeitet."; return }
    $erledigt = Join-Path $RadiologieOrdner "erledigt"
    foreach ($f in $dateien) {
        # erst verschieben (gelingt nicht, solange die Datei noch geschrieben wird), damit sie nie zweimal geoeffnet wird
        try {
            if (-not (Test-Path -LiteralPath $erledigt)) { New-Item -ItemType Directory -Path $erledigt -Force | Out-Null }
            $ziel = Join-Path $erledigt $f.Name
            if (Test-Path -LiteralPath $ziel) { $ziel = Join-Path $erledigt ("{0}_{1:yyyy-MM-dd_HH-mm-ss}{2}" -f $f.BaseName, (Get-Date), $f.Extension) }
            Move-Item -LiteralPath $f.FullName -Destination $ziel -ErrorAction Stop
        } catch { continue }   # gesperrt: naechste Minute
        Log "Zugangsschreiben: $($f.Name)"
        try {
            $json = & $py $leser $ziel
            $daten = $json | ConvertFrom-Json
            if ($daten.fehler) { Log "  Datei nicht lesbar: $($daten.fehler)"; [console]::Beep(500, 300); continue }
            $adressen = Zugangs-Adressen $daten
            if ($adressen.Count -eq 0) { Log "  Keine Portaladresse gefunden (liegt in $erledigt)."; [console]::Beep(500, 300); continue }
            $pat = $null
            try { $pat = Bestimme-Patient $f.BaseName $daten.text $ziel } catch { Log "  Patient nicht ermittelbar ($($_.Exception.Message))" }
            foreach ($u in $adressen) { Oeffne-Portal $u $false $pat }
        } catch { Log "  Fehler: $($_.Exception.Message)" }
    }
}

function Verarbeite([string]$daten) {
    $daten = $daten.Trim([char[]]@(13, 10, 0, 32))
    if ($daten -eq "") { return }
    $start = $daten.IndexOf("<MP")
    if ($start -ge 0) {
        $ende = $daten.LastIndexOf("</MP>")
        if ($ende -gt $start) { $xml = $daten.Substring($start, $ende + 5 - $start) }
        else { $xml = $daten.Substring($start); Log "Warnung: Ende </MP> fehlt, trotzdem gespeichert." }
        # denselben Plan nicht doppelt speichern (z. B. Scanner im Staender)
        if ($xml -eq $script:letzterPlan -and ((Get-Date) - $script:letzterPlanZeit).TotalSeconds -lt 10) {
            Log "Gleicher Plan erneut gelesen - ignoriert."; return
        }
        $script:letzterPlan = $xml; $script:letzterPlanZeit = Get-Date
        Speichere-BMP $xml
    } elseif ($daten -match '^https?://\S+$') {
        Oeffne-Portal $daten
    } elseif ($KurzcodesTippen) {
        Tippe-Text $daten
        Log "Barcode getippt: $daten"
    }
}

# ---------------------------- Hauptschleife ----------------------------
$Host.UI.RawUI.WindowTitle = "BMP-Scanner (nicht schliessen)"
$script:letzterPlan = ""; $script:letzterPlanZeit = Get-Date "2000-01-01"
$script:letztesAufraeumen = Get-Date "2000-01-01"
$script:letzteUrl = ""; $script:letzteUrlZeit = Get-Date "2000-01-01"
$script:MoTreiber = $null
$script:letzteRadiologie = Get-Date "2000-01-01"
$script:PatListeZeit = $null
$script:Python = $null
$script:bekannt = $null   # Dateinamen in P:\BMP beim letzten Aufraeumen (erkennt aus alt zurueckgeholte Dateien)
Log "BMP-Scanner gestartet. Zielordner: $Ordner (sonst $Netzordner)"

function Richte-RadiologieOrdnerEin {
    # fuer neue PCs: Ordner anlegen und Desktop-Verknuepfung "Radiologie", falls noch keine Verknuepfung auf den Ordner da ist
    if ([string]::IsNullOrEmpty($RadiologieOrdner)) { return }
    if (-not (Test-Path -LiteralPath $RadiologieOrdner)) {
        New-Item -ItemType Directory -Path $RadiologieOrdner -Force | Out-Null
        Log "Ordner $RadiologieOrdner angelegt (dort gespeicherte Zugangsschreiben werden jede Minute geoeffnet)."
    }
    $wsh = New-Object -ComObject WScript.Shell
    $ziel = $RadiologieOrdner.TrimEnd('\')
    foreach ($d in @([Environment]::GetFolderPath('Desktop'), [Environment]::GetFolderPath('CommonDesktopDirectory'))) {
        if (-not $d -or -not (Test-Path -LiteralPath $d)) { continue }
        foreach ($l in @(Get-ChildItem -LiteralPath $d -Filter *.lnk -File -ErrorAction SilentlyContinue)) {
            try { if ($wsh.CreateShortcut($l.FullName).TargetPath.TrimEnd('\') -ieq $ziel) { return } } catch {}
        }
    }
    $desk = [Environment]::GetFolderPath('Desktop')
    if (-not $desk -or -not (Test-Path -LiteralPath $desk)) { return }
    $pfad = Join-Path $desk "Radiologie.lnk"
    if (Test-Path -LiteralPath $pfad) { $pfad = Join-Path $desk "Radiologie-Zugangsschreiben.lnk" }
    $lk = $wsh.CreateShortcut($pfad)
    $lk.TargetPath = $ziel
    $lk.Description = "Radiologie-Zugangsschreiben hier speichern: der BMP-Scanner oeffnet sie innerhalb einer Minute im Browser"
    $lk.Save()
    Log "Desktop-Verknuepfung $(Split-Path $pfad -Leaf) auf $ziel angelegt."
}
try { Richte-RadiologieOrdnerEin } catch { Log "Hinweis: Radiologie-Ordner/Verknuepfung nicht eingerichtet ($($_.Exception.Message))" }

while ($true) {
    $com = Finde-ScannerPort
    Aufraeumen
    try { Verarbeite-Radiologieordner } catch { Log "Fehler im Radiologie-Ordner: $($_.Exception.Message)" }
    if (-not $com) {
        # nur einmal melden (ohne Scanner, z. B. ANMH, laeuft das Skript nur fuer den Radiologie-Ordner)
        if (-not $script:keinScannerGemeldet) { Log "Kein Honeywell-Scanner im COM-Modus gefunden - suche alle 5 s weiter; $RadiologieOrdner wird trotzdem abgearbeitet."; $script:keinScannerGemeldet = $true }
        Setze-Status "warte" "wartet auf Scanner"; Start-Sleep 5; continue
    }
    $script:keinScannerGemeldet = $false

    $sp = New-Object System.IO.Ports.SerialPort $com, 115200, ([System.IO.Ports.Parity]::None), 8, ([System.IO.Ports.StopBits]::One)
    $sp.Encoding = $Latin1
    $sp.DtrEnable = $true; $sp.RtsEnable = $true
    try {
        $sp.Open()
        Setze-Status "bereit" "bereit an $com"
        Log "Bereit an $com - Medikationsplan einfach scannen."
        $puffer = ""; $letzteDaten = Get-Date
        while ($true) {
            $neu = $sp.ReadExisting()
            if ($neu.Length -gt 0) { $puffer += $neu; $letzteDaten = Get-Date }
            # vollstaendiger Plan da, oder 400 ms Ruhe nach einem Kurzcode
            $fertig = ($puffer.Contains("</MP>")) -or
                      ($puffer.Length -gt 0 -and ((Get-Date) - $letzteDaten).TotalMilliseconds -gt 400)
            if ($fertig) {
                if ($puffer.Contains("</MP>")) {
                    $i = $puffer.IndexOf("</MP>") + 5
                    $teil = $puffer.Substring(0, $i); $puffer = $puffer.Substring($i)
                } else { $teil = $puffer; $puffer = "" }
                try { Verarbeite $teil } catch { Log "Fehler: $($_.Exception.Message)" }
            }
            Aufraeumen
            # nur wenn gerade kein Scan hereinkommt
            if ($puffer.Length -eq 0) { try { Verarbeite-Radiologieordner } catch { Log "Fehler im Radiologie-Ordner: $($_.Exception.Message)" } }
            Start-Sleep -Milliseconds 50
        }
    } catch {
        Setze-Status "warte" "Verbindung zu $com unterbrochen"
        Log "Verbindung zu $com unterbrochen ($($_.Exception.Message)) - neuer Versuch in 5 s ..."
        Start-Sleep 5
    } finally {
        try { if ($sp.IsOpen) { $sp.Close() } } catch {}
        $sp.Dispose()
    }
}
