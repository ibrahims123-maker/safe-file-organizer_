param([string]$OutputFolder = "")

# =====================================================================
#  SAFE FILE ORGANIZER
#  Review-first file organiser: scan -> edit CSV plan -> apply approved rows.
#  Edit the TEXT BLOCK below to change the About / Professional / How-to tabs.
# =====================================================================

# ---- Editable text (shown in the About Me and How to Use tabs) ----
$AboutMeText = @"
ABOUT ME

Hi, I'm Ibrahim Shaikh, an MSc Physics student who enjoys building practical tools
with scripting, simulation and electronics.

I built Safe File Organizer because I wanted to tidy large folders without ever
risking my originals.

GitHub : https://github.com/ibrahims123-maker/safe-file-organizer_
Contact: ibrahimshaikhss956@gmail.com

(Edit this text at the top of the script, in the `$AboutMeText block.)


PROFESSIONAL SUMMARY

Safe File Organizer is a review-first Windows utility for sorting and renaming files.
It never changes anything on its own. Every action is written to an editable CSV plan
and is executed only after you approve it row by row.

Key points
 - Non-destructive by default: COPY into a separate output folder.
 - Protected folders are never scanned or modified.
 - Apply is restricted to files inside the chosen main folder.
 - Optional AI-assisted image naming with Claude, OpenAI, Gemini, OpenRouter, Groq,
   Mistral, or any OpenAI-compatible / local model (e.g. Ollama).
 - API keys are never written to disk.
 - Every run produces an HTML report and an Apply log for an audit trail.
"@

$HowToText = @"
HOW TO USE

1. CHOOSE FOLDER MODE
   Default : fields are filled from your saved defaults. Edit them right here and
             press 'Save as default' to keep the changes.
   Manual  : fields are blank so you pick everything by hand each time.
             Your saved defaults are NOT touched.
   'Reset to original defaults' restores the built-in starting values
   (Downloads as source, Documents\Organised_Files as output).

2. SET THE FOLDERS
   - Main folder (source): the folder you want to organise.
   - Folders to scan: optional sub-folders. Leave empty to scan the whole main folder.
   - Protected folders: never scanned and never changed.
   - Output folder: must be OUTSIDE the main folder.

3. SCAN & CREATE PLAN
   Creates File_Review_Plan.csv and File_Review_Report.html in the output folder.
   Nothing is copied, moved or renamed at this stage.

4. REVIEW THE CSV
   Open the CSV in Excel/Notepad and type YES in the Approved column for the files you want.
   Action can be COPY (default), MOVE, or RENAME (renames in the same folder; needs NewName).
   Save it as CSV.

5. (OPTIONAL) SUGGEST IMAGE NAMES
   Pick a provider, paste an API key (or leave it empty for a local model), and click
   'SUGGEST IMAGE NAMES'. Images are resized and sent to that provider. Suggested names
   go into the NewName column of File_Review_Plan_named.csv for you to review.

6. APPLY APPROVED PLAN
   Select the reviewed CSV. Only rows with Approved=YES are processed, and only files
   inside the main folder. A log is written to Apply_Log.csv.

API KEYS
   Keys are read from the environment (ANTHROPIC_API_KEY, OPENAI_API_KEY, GEMINI_API_KEY,
   GOOGLE_API_KEY, OPENROUTER_API_KEY, GROQ_API_KEY, MISTRAL_API_KEY) or typed in the box.
   They are never saved. Model names are editable, so any model your key supports will work.

HEADER IMAGE
   The picture panel on the right shows header.png (or header.jpg) from the script's folder.
"@

# ---- Load assemblies ----
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# Highlighted input look (input boxes + fonts)
$script:InputBack   = [System.Drawing.Color]::FromArgb(255, 248, 205)
$script:InputLocked = [System.Drawing.Color]::FromArgb(225, 225, 225)
$script:InputFore   = [System.Drawing.Color]::FromArgb(10, 10, 60)
$script:InputFont   = New-Object System.Drawing.Font("Segoe UI", 10, [System.Drawing.FontStyle]::Bold)
$script:LabelFont   = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
$script:LabelFore   = [System.Drawing.Color]::FromArgb(20, 40, 90)

$scriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }

# ---- Helpers ----
function Normalize-Path([string]$p) {
    try { return [System.IO.Path]::GetFullPath($p).TrimEnd('\') } catch { return $p.TrimEnd('\') }
}

function Is-UnderPath {
    param([string]$Candidate, [string]$Parent)
    if (!$Candidate -or !$Parent) { return $false }
    $c = Normalize-Path $Candidate
    $p = (Normalize-Path $Parent) + '\'
    return $c.StartsWith($p, [StringComparison]::OrdinalIgnoreCase)
}

function Is-SamePath {
    param([string]$A, [string]$B)
    return [string]::Equals((Normalize-Path $A), (Normalize-Path $B), [StringComparison]::OrdinalIgnoreCase)
}

function Show-FolderPicker {
    param([string]$Description = "Choose a folder", [string]$StartPath = "")
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = $Description
    $dlg.ShowNewFolderButton = $true
    if ($StartPath -and (Test-Path -LiteralPath $StartPath)) { $dlg.SelectedPath = $StartPath }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { return $dlg.SelectedPath }
    return $null
}

function Get-Category([string]$ext) {
    switch -Regex ($ext.ToLower()) {
        '^\.(jpg|jpeg|png|gif|bmp|tif|tiff|webp|heic|svg)$'      { return "Images" }
        '^\.(mp4|mkv|avi|mov|wmv|flv|webm|m4v)$'                 { return "Videos" }
        '^\.(mp3|wav|flac|aac|ogg|m4a|wma)$'                     { return "Audio" }
        '^\.(pdf)$'                                              { return "PDFs" }
        '^\.(doc|docx|odt|rtf|txt|md|tex)$'                      { return "Documents" }
        '^\.(xls|xlsx|csv|ods)$'                                 { return "Spreadsheets" }
        '^\.(ppt|pptx|odp)$'                                     { return "Presentations" }
        '^\.(zip|rar|7z|tar|gz|bz2)$'                            { return "Archives" }
        '^\.(exe|msi|bat|cmd|ps1|py|js|html|htm|css|cpp|c|h|java|json|xml)$' { return "Code_and_Programs" }
        default                                                  { return "Other" }
    }
}

# Makes a user/AI supplied name safe to use as a Windows file name
function Get-SafeFileName([string]$name, [string]$fallbackExt) {
    $nn = $name.Trim()
    foreach ($c in [System.IO.Path]::GetInvalidFileNameChars()) { $nn = $nn.Replace([string]$c, '_') }
    $nn = $nn.Trim().Trim('.')
    if (!$nn) { throw "Skipped: NewName is empty or invalid" }
    if ($nn -match '^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\..*)?$') { throw "Skipped: reserved Windows name" }
    if (-not [System.IO.Path]::GetExtension($nn)) { $nn += $fallbackExt }
    if ($nn.Length -gt 150) { $nn = $nn.Substring(0, 150) }
    return $nn
}

# Stops spreadsheet programs treating a file name as a formula (CSV injection)
function Protect-CsvCell([string]$s) {
    if ($s -match '^[=+\-@]') { return "'" + $s }
    return $s
}

# API keys may only travel over HTTPS (plain HTTP is allowed for local servers only)
function Test-SafeEndpoint([string]$url) {
    try {
        $u = [Uri]$url
        if ($u.Scheme -eq 'https') { return $true }
        if ($u.Scheme -eq 'http' -and $u.Host -in @('localhost', '127.0.0.1', '::1', '[::1]')) { return $true }
    } catch {}
    return $false
}

# ---- Settings (folders only; API keys are NEVER saved) ----
$settingsPath = Join-Path $env:APPDATA "SafeFileOrganizer\settings.json"

function Get-OriginalDefaults {
    $dl  = Join-Path $env:USERPROFILE "Downloads"
    $out = Join-Path ([Environment]::GetFolderPath('MyDocuments')) "Organised_Files"
    return @{ Source = $dl; Output = $out; ScanFolders = @(); ProtectedFolders = @(); ImagePath = "" }
}

function Load-Settings {
    $d = Get-OriginalDefaults
    try {
        if (Test-Path -LiteralPath $settingsPath) {
            $j = Get-Content -LiteralPath $settingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($j.Source)           { $d.Source = [string]$j.Source }
            if ($j.Output)           { $d.Output = [string]$j.Output }
            if ($j.ScanFolders)      { $d.ScanFolders = @($j.ScanFolders | ForEach-Object { [string]$_ }) }
            if ($j.ProtectedFolders) { $d.ProtectedFolders = @($j.ProtectedFolders | ForEach-Object { [string]$_ }) }
            if ($j.ImagePath)        { $d.ImagePath = [string]$j.ImagePath }
        }
    } catch {}
    return $d
}

function Save-Settings($d) {
    $dir = Split-Path -Parent $settingsPath
    New-Item -ItemType Directory -Force -Path $dir | Out-Null
    ($d | ConvertTo-Json -Depth 5) | Set-Content -LiteralPath $settingsPath -Encoding UTF8
}

$script:Settings = Load-Settings

# ---- Core logic ----
function New-Plan {
    param([string]$Root, [string[]]$ScanFolders, [string[]]$ProtectedFolders, [string]$OutDir, [bool]$PreApprove = $false)
    if (!$ScanFolders -or $ScanFolders.Count -eq 0) { $ScanFolders = @($Root) }
    $seen = @{}
    $rows = New-Object System.Collections.ArrayList
    foreach ($s in $ScanFolders) {
        if (!(Test-Path -LiteralPath $s -PathType Container)) { continue }
        $files = Get-ChildItem -LiteralPath $s -File -Recurse -Force -ErrorAction SilentlyContinue
        foreach ($f in $files) {
            $full = $f.FullName
            if ($f.Attributes -band [System.IO.FileAttributes]::ReparsePoint) { continue }   # skip links/shortcuts-to-elsewhere
            if ($seen.ContainsKey($full.ToLower())) { continue }
            if ($OutDir -and (Is-UnderPath -Candidate $full -Parent $OutDir)) { continue }
            $skip = $false
            foreach ($p in $ProtectedFolders) {
                if ($p -and (Is-UnderPath -Candidate $full -Parent $p)) { $skip = $true; break }
            }
            if ($skip) { continue }
            $seen[$full.ToLower()] = $true
            $cat = Get-Category $f.Extension
            [void]$rows.Add([pscustomobject]@{
                Approved       = $(if ($PreApprove) { "YES" } else { "" })
                Action         = "COPY"
                SourcePath     = $full
                FileName       = (Protect-CsvCell $f.Name)
                Category       = $cat
                SizeKB         = [math]::Round($f.Length / 1KB, 1)
                Modified       = $f.LastWriteTime.ToString("yyyy-MM-dd HH:mm")
                NewName        = ""
            })
        }
    }
    return ,$rows.ToArray()
}

function Write-HtmlReport {
    param($Rows, [string]$Path, [string]$Root, [string]$OutDir)
    $enc = { param($s) [System.Net.WebUtility]::HtmlEncode([string]$s) }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html><html><head><meta charset="utf-8"><title>File Review Report</title>')
    [void]$sb.AppendLine('<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222}h1{color:#1a3a6b}')
    [void]$sb.AppendLine('table{border-collapse:collapse;width:100%}th,td{border:1px solid #ccc;padding:5px 8px;font-size:13px;text-align:left}')
    [void]$sb.AppendLine('th{background:#1a3a6b;color:#fff}tr:nth-child(even){background:#f4f7fb}.sum span{display:inline-block;margin:4px 10px 4px 0;padding:4px 10px;background:#e3ecf9;border-radius:12px}</style></head><body>')
    [void]$sb.AppendLine("<h1>File Review Report</h1>")
    [void]$sb.AppendLine("<p>Source: $(& $enc $Root)<br>Output: $(& $enc $OutDir)<br>Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm')<br>Files found: $(@($Rows).Count)</p>")
    $groups = $Rows | Group-Object Category | Sort-Object Count -Descending
    [void]$sb.AppendLine('<div class="sum">')
    foreach ($g in $groups) { [void]$sb.AppendLine("<span>$(& $enc $g.Name): $($g.Count)</span>") }
    [void]$sb.AppendLine('</div><table><tr><th>#</th><th>File</th><th>Category</th><th>Size (KB)</th><th>Modified</th><th>Source</th></tr>')
    $i = 1
    foreach ($r in $Rows) {
        [void]$sb.AppendLine("<tr><td>$i</td><td>$(& $enc $r.FileName)</td><td>$(& $enc $r.Category)</td><td>$($r.SizeKB)</td><td>$($r.Modified)</td><td>$(& $enc $r.SourcePath)</td></tr>")
        $i++
    }
    [void]$sb.AppendLine('</table></body></html>')
    [System.IO.File]::WriteAllText($Path, $sb.ToString(), (New-Object System.Text.UTF8Encoding($true)))
}

function Apply-ApprovedPlan {
    param([string]$CsvPath, [string]$DestinationRoot, [string[]]$ProtectedFolders, [string]$AllowedRoot)
    # Force the standard column names so a damaged header row cannot break Apply
    $rows = @(Import-Csv -LiteralPath $CsvPath -Encoding UTF8 -Header Approved,Action,SourcePath,FileName,Category,SizeKB,Modified,NewName | Select-Object -Skip 1)
    New-Item -ItemType Directory -Force -Path $DestinationRoot | Out-Null
    $log = New-Object System.Collections.ArrayList
    $total = @($rows).Count
    $approved = 0
    foreach ($r in $rows) {
        if ([string]$r.Approved -notmatch '^\s*(YES|Y|TRUE|1)\s*$') { continue }
        $approved++
        $src = $r.SourcePath
        $status = "OK"
        try {
            if (!(Test-Path -LiteralPath $src -PathType Leaf)) { throw "Source missing" }
            # SECURITY: a CSV can be edited by anyone, so only touch files inside the main folder
            if (!(Is-UnderPath -Candidate $src -Parent $AllowedRoot)) { throw "Blocked: source is outside the main folder" }
            foreach ($p in $ProtectedFolders) {
                if ($p -and (Is-UnderPath -Candidate $src -Parent $p)) { throw "Inside protected folder" }
            }
            $srcExt = [System.IO.Path]::GetExtension($src)
            $finalName = Split-Path -Leaf $src
            if ($r.NewName -and $r.NewName.Trim()) { $finalName = Get-SafeFileName $r.NewName $srcExt }
            if ($r.Action -match '^\s*RENAME\s*$') {
                if (!($r.NewName -and $r.NewName.Trim())) { throw "Skipped: RENAME needs a NewName" }
                $srcDir = Split-Path -Parent $src
                $dest = Join-Path $srcDir $finalName
                if ([string]::Equals($dest, $src, [StringComparison]::OrdinalIgnoreCase)) { throw "Skipped: new name is the same as the old name" }
                if (Test-Path -LiteralPath $dest) { throw "Skipped: a file with that name already exists in the same folder" }
                Rename-Item -LiteralPath $src -NewName $finalName
            } else {
                if (Is-UnderPath -Candidate $src -Parent $DestinationRoot) { throw "Source is inside the destination folder" }
                $cat = if ($r.Category) { $r.Category } else { "Other" }
                if ($cat -notin @('Images','Videos','Audio','PDFs','Documents','Spreadsheets','Presentations','Archives','Code_and_Programs','Other')) { $cat = "Other" }
                $destDir = Join-Path $DestinationRoot $cat
                New-Item -ItemType Directory -Force -Path $destDir | Out-Null
                $dest = Join-Path $destDir $finalName
                if (Test-Path -LiteralPath $dest) { throw "Skipped: a file with the same name already exists (rename it with NewName)" }
                if ($r.Action -match '^\s*MOVE\s*$') {
                    Move-Item -LiteralPath $src -Destination $dest
                } else {
                    Copy-Item -LiteralPath $src -Destination $dest
                }
            }
        } catch {
            $status = "FAILED: " + $_.Exception.Message
        }
        [void]$log.Add([pscustomobject]@{ Source = $src; Action = $r.Action; Status = $status })
    }
    $logPath = Join-Path $DestinationRoot "Apply_Log.csv"
    if ($log.Count -gt 0) { $log | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8 }
    $ok = @($log | Where-Object { $_.Status -eq 'OK' }).Count
    return [pscustomobject]@{ Total = $total; Approved = $approved; Done = $ok; Failed = ($approved - $ok); Log = $logPath }
}

# ---- Image naming with any vision API (images only) ----
try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]'Tls12,Tls13' }
catch { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12 }

function Get-ImagePayload([string]$path) {
    $ext = [System.IO.Path]::GetExtension($path).ToLower()
    if ($ext -in '.jpg', '.jpeg', '.png', '.gif', '.bmp') {
        $img = [System.Drawing.Image]::FromFile($path)
        try {
            $scale = [math]::Min(1.0, 1024.0 / [math]::Max($img.Width, $img.Height))
            $nw = [math]::Max(1, [int]($img.Width * $scale))
            $nh = [math]::Max(1, [int]($img.Height * $scale))
            $bmp = New-Object System.Drawing.Bitmap($nw, $nh)
            $g = [System.Drawing.Graphics]::FromImage($bmp)
            $g.Clear([System.Drawing.Color]::White)
            $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
            $g.DrawImage($img, 0, 0, $nw, $nh)
            $ms = New-Object System.IO.MemoryStream
            $bmp.Save($ms, [System.Drawing.Imaging.ImageFormat]::Jpeg)
            $g.Dispose(); $bmp.Dispose()
            return @{ Data = [Convert]::ToBase64String($ms.ToArray()); Media = "image/jpeg" }
        } finally { $img.Dispose() }
    }
    if ($ext -eq '.webp') {
        if ((Get-Item -LiteralPath $path).Length -gt 3500000) { throw "WEBP too large" }
        return @{ Data = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($path)); Media = "image/webp" }
    }
    throw "Unsupported image type $ext"
}

function Post-Json {
    param([string]$Uri, [hashtable]$Headers, $Body)
    $json = ConvertTo-Json -InputObject $Body -Depth 12
    for ($try = 1; $try -le 2; $try++) {
        try {
            return Invoke-RestMethod -Uri $Uri -Method Post -Headers $Headers -ContentType "application/json" `
                -Body ([System.Text.Encoding]::UTF8.GetBytes($json)) -TimeoutSec 120
        } catch {
            if ($try -eq 1 -and $_.Exception.Message -match '429|529|503|overloaded') { Start-Sleep -Seconds 6; continue }
            $detail = ""
            try { $detail = (New-Object System.IO.StreamReader($_.Exception.Response.GetResponseStream())).ReadToEnd() } catch {}
            throw ($_.Exception.Message + " " + $detail)
        }
    }
}

function Get-ImageName {
    param([string]$Path, [string]$ApiKey, [string]$Provider, [string]$Model, [string]$BaseUrl)
    $pl = Get-ImagePayload $Path
    $prompt = "Look at this image and reply with ONLY a short descriptive file name of 3 to 6 words, in Title_Case with underscores, no file extension, no quotes, no explanation. If it is a handwritten or text page, name it after its topic or title."
    $text = ""
    switch ($Provider) {
        "Claude" {
            $body = @{
                model = $Model; max_tokens = 60
                messages = @(@{ role = "user"; content = @(
                    @{ type = "image"; source = @{ type = "base64"; media_type = $pl.Media; data = $pl.Data } },
                    @{ type = "text"; text = $prompt } ) })
            }
            $resp = Post-Json -Uri "https://api.anthropic.com/v1/messages" -Headers @{ "x-api-key" = $ApiKey; "anthropic-version" = "2023-06-01" } -Body $body
            $text = [string]$resp.content[0].text
        }
        "Gemini" {
            $body = @{ contents = @(@{ parts = @(
                @{ text = $prompt },
                @{ inline_data = @{ mime_type = $pl.Media; data = $pl.Data } } ) }) }
            $uri = "https://generativelanguage.googleapis.com/v1beta/models/${Model}:generateContent"
            $resp = Post-Json -Uri $uri -Headers @{ "x-goog-api-key" = $ApiKey } -Body $body
            $text = [string]$resp.candidates[0].content.parts[0].text
        }
        default {
            # OpenAI and any OpenAI-compatible server (OpenRouter, Groq, Mistral, Ollama, LM Studio, ...)
            $base = $BaseUrl.TrimEnd('/')
            $body = @{
                model = $Model
                messages = @(@{ role = "user"; content = @(
                    @{ type = "text"; text = $prompt },
                    @{ type = "image_url"; image_url = @{ url = ("data:" + $pl.Media + ";base64," + $pl.Data) } } ) })
            }
            $hdr = @{}
            if ($ApiKey) { $hdr["Authorization"] = "Bearer $ApiKey" }
            $resp = Post-Json -Uri "$base/chat/completions" -Headers $hdr -Body $body
            $text = [string]$resp.choices[0].message.content
        }
    }
    $name = ($text.Trim() -split "`n")[0].Trim()
    $name = ($name -replace '[^A-Za-z0-9_\- ]', '').Trim() -replace '\s+', '_'
    if ($name.Length -gt 60) { $name = $name.Substring(0, 60).TrimEnd('_') }
    if (!$name) { throw "Empty name returned" }
    return $name
}

# ---- Provider presets (any key works; model and URL stay editable) ----
$Providers = @(
    @{ Label = "Claude (Anthropic)";   Type = "Claude"; Model = "claude-haiku-5-5"; Base = "";                                 Env = @("ANTHROPIC_API_KEY"); KeyOptional = $false },
    @{ Label = "OpenAI";               Type = "OpenAI"; Model = "gpt-4o-mini";       Base = "https://api.openai.com/v1";       Env = @("OPENAI_API_KEY");    KeyOptional = $false },
    @{ Label = "Google Gemini";        Type = "Gemini";        Model = "gemini-2.5-flash";  Base = "";                                 Env = @("GEMINI_API_KEY","GOOGLE_API_KEY"); KeyOptional = $false },
    @{ Label = "OpenRouter";           Type = "OpenAI";        Model = "openai/gpt-4o-mini"; Base = "https://openrouter.ai/api/v1";   Env = @("OPENROUTER_API_KEY"); KeyOptional = $false },
    @{ Label = "Groq";                 Type = "OpenAI";        Model = "meta-llama/llama-4-scout-17b-16e-instruct"; Base = "https://api.groq.com/openai/v1"; Env = @("GROQ_API_KEY"); KeyOptional = $false },
    @{ Label = "Mistral";              Type = "OpenAI";        Model = "pixtral-12b-2409";  Base = "https://api.mistral.ai/v1";       Env = @("MISTRAL_API_KEY");   KeyOptional = $false },
    @{ Label = "Custom / local (Ollama, LM Studio, any OpenAI-compatible)"; Type = "OpenAI"; Model = "llava"; Base = "http://localhost:11434/v1"; Env = @(); KeyOptional = $true }
)

# =====================================================================
#  FORM
# =====================================================================
$form = New-Object System.Windows.Forms.Form
$form.Text = "Safe File Organizer"
$form.ClientSize = New-Object System.Drawing.Size(1100, 830)
$form.StartPosition = "CenterScreen"
$form.FormBorderStyle = "FixedDialog"
$form.MaximizeBox = $false

function New-Label($text, $x, $y, $w, $h) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text
    $l.Location = New-Object System.Drawing.Point($x, $y)
    $l.Size = New-Object System.Drawing.Size($w, $h)
    return $l
}
function New-Button($text, $x, $y, $w, $h) {
    $b = New-Object System.Windows.Forms.Button
    $b.Text = $text
    $b.Location = New-Object System.Drawing.Point($x, $y)
    $b.Size = New-Object System.Drawing.Size($w, $h)
    return $b
}
function New-TextPage($title, $text) {
    $page = New-Object System.Windows.Forms.TabPage
    $page.Text = $title
    $tb = New-Object System.Windows.Forms.TextBox
    $tb.Multiline = $true
    $tb.ReadOnly = $true
    $tb.ScrollBars = "Vertical"
    $tb.Font = New-Object System.Drawing.Font("Consolas", 10)
    $tb.BackColor = [System.Drawing.Color]::White
    $tb.Dock = "Fill"
    $tb.Text = ($text -replace "`r?`n", "`r`n")
    $tb.Select(0, 0)
    $page.Controls.Add($tb)
    return $page
}

# ---- Tabs ----
$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Location = New-Object System.Drawing.Point(10, 10)
$tabs.Size = New-Object System.Drawing.Size(740, 810)
$form.Controls.Add($tabs)

$tabOrg = New-Object System.Windows.Forms.TabPage
$tabOrg.Text = "Organizer"
$tabs.TabPages.Add($tabOrg)
$tabs.TabPages.Add((New-TextPage "About Me" $AboutMeText))
$tabs.TabPages.Add((New-TextPage "How to Use" $HowToText))

# ---- Folder mode: Default / Manual ----
$modeGroup = New-Object System.Windows.Forms.GroupBox
$modeGroup.Text = "Folder mode"
$modeGroup.Location = New-Object System.Drawing.Point(12, 8)
$modeGroup.Size = New-Object System.Drawing.Size(705, 56)
$tabOrg.Controls.Add($modeGroup)

$rbDefault = New-Object System.Windows.Forms.RadioButton
$rbDefault.Text = "Default (editable)"
$rbDefault.Location = New-Object System.Drawing.Point(12, 22)
$rbDefault.Size = New-Object System.Drawing.Size(130, 24)
$modeGroup.Controls.Add($rbDefault)

$rbManual = New-Object System.Windows.Forms.RadioButton
$rbManual.Text = "Manual"
$rbManual.Location = New-Object System.Drawing.Point(150, 22)
$rbManual.Size = New-Object System.Drawing.Size(80, 24)
$modeGroup.Controls.Add($rbManual)

$saveDefBtn = New-Button "Save as default" 300 18 130 28
$modeGroup.Controls.Add($saveDefBtn)
$resetDefBtn = New-Button "Reset to original defaults" 440 18 170 28
$modeGroup.Controls.Add($resetDefBtn)

# ---- Main folder ----
$tabOrg.Controls.Add((New-Label "Main folder (source):" 18 75 400 22))
$rootBox = New-Object System.Windows.Forms.TextBox
$rootBox.Location = New-Object System.Drawing.Point(18, 100)
$rootBox.Size = New-Object System.Drawing.Size(590, 25)
$tabOrg.Controls.Add($rootBox)
$rootBtn = New-Button "Browse..." 620 98 95 28
$rootBtn.Add_Click({
    $p = Show-FolderPicker "Choose the main folder" $rootBox.Text
    if ($p) { $rootBox.Text = $p }
})
$tabOrg.Controls.Add($rootBtn)

# ---- Scan folders ----
$tabOrg.Controls.Add((New-Label "Folders to scan (leave empty = scan whole main folder):" 18 138 500 22))
$scanList = New-Object System.Windows.Forms.ListBox
$scanList.Location = New-Object System.Drawing.Point(18, 163)
$scanList.Size = New-Object System.Drawing.Size(420, 90)
$scanList.SelectionMode = "MultiExtended"
$scanList.HorizontalScrollbar = $true
$tabOrg.Controls.Add($scanList)

$addScan = New-Button "Add scan folder..." 450 163 165 30
$addScan.Add_Click({
    if (!$rootBox.Text -or !(Test-Path -LiteralPath $rootBox.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Choose the main folder first."); return
    }
    $p = Show-FolderPicker "Choose a folder to scan" $rootBox.Text
    if ($p) {
        if (!(Is-UnderPath -Candidate $p -Parent $rootBox.Text) -and !(Is-SamePath $p $rootBox.Text)) {
            [System.Windows.Forms.MessageBox]::Show("Select a folder inside the main folder."); return
        }
        if (!$scanList.Items.Contains($p)) { [void]$scanList.Items.Add($p) }
    }
})
$tabOrg.Controls.Add($addScan)

$removeScan = New-Button "Remove selected" 450 200 165 30
$removeScan.Add_Click({
    while ($scanList.SelectedItems.Count -gt 0) { $scanList.Items.Remove($scanList.SelectedItems[0]) }
})
$tabOrg.Controls.Add($removeScan)

# ---- Protected folders ----
$tabOrg.Controls.Add((New-Label "Protected folders (never scanned or changed):" 18 265 500 22))
$protectList = New-Object System.Windows.Forms.ListBox
$protectList.Location = New-Object System.Drawing.Point(18, 290)
$protectList.Size = New-Object System.Drawing.Size(420, 90)
$protectList.SelectionMode = "MultiExtended"
$protectList.HorizontalScrollbar = $true
$tabOrg.Controls.Add($protectList)

$addProtect = New-Button "Add protected folder..." 450 290 165 30
$addProtect.Add_Click({
    if (!$rootBox.Text -or !(Test-Path -LiteralPath $rootBox.Text)) {
        [System.Windows.Forms.MessageBox]::Show("Choose the main folder first."); return
    }
    $p = Show-FolderPicker "Choose a folder to protect from scanning and changes" $rootBox.Text
    if ($p) {
        if (!(Is-UnderPath -Candidate $p -Parent $rootBox.Text) -and !(Is-SamePath $p $rootBox.Text)) {
            [System.Windows.Forms.MessageBox]::Show("Select a folder inside the main folder."); return
        }
        if (!$protectList.Items.Contains($p)) { [void]$protectList.Items.Add($p) }
    }
})
$tabOrg.Controls.Add($addProtect)

$removeProtect = New-Button "Remove selected" 450 327 165 30
$removeProtect.Add_Click({
    while ($protectList.SelectedItems.Count -gt 0) { $protectList.Items.Remove($protectList.SelectedItems[0]) }
})
$tabOrg.Controls.Add($removeProtect)

# ---- Output folder ----
$tabOrg.Controls.Add((New-Label "Organised output folder (separate from originals):" 18 395 450 22))
$destBox = New-Object System.Windows.Forms.TextBox
$destBox.Location = New-Object System.Drawing.Point(18, 420)
$destBox.Size = New-Object System.Drawing.Size(590, 25)
$tabOrg.Controls.Add($destBox)
$destBtn = New-Button "Browse..." 620 418 95 28
$destBtn.Add_Click({
    $p = Show-FolderPicker "Choose where organised copies will be created" $destBox.Text
    if ($p) { $destBox.Text = $p }
})
$tabOrg.Controls.Add($destBtn)

# ---- Info ----
$info = New-Label "Safe mode: scan creates a report only. The CSV plan is editable. Nothing is changed unless you approve rows and run Apply." 18 458 700 38
$info.ForeColor = [System.Drawing.Color]::DarkBlue
$tabOrg.Controls.Add($info)

# ---- Scan / Apply ----
$preBox = New-Object System.Windows.Forms.CheckBox
$preBox.Text = "Pre-approve all rows (Approved=YES)"
$preBox.Location = New-Object System.Drawing.Point(480, 503)
$preBox.Size = New-Object System.Drawing.Size(250, 24)
$tabOrg.Controls.Add($preBox)

$scanBtn = New-Button "SCAN && CREATE PLAN" 18 497 210 36
$scanBtn.BackColor = [System.Drawing.Color]::FromArgb(220, 240, 220)
$scanBtn.Add_Click({
    try {
        $root = $rootBox.Text.Trim()
        $out  = $destBox.Text.Trim()
        if (!$root -or !(Test-Path -LiteralPath $root -PathType Container)) {
            [System.Windows.Forms.MessageBox]::Show("Select a valid main folder."); return
        }
        if (!$out) {
            [System.Windows.Forms.MessageBox]::Show("Choose an output folder."); return
        }
        $root = (Resolve-Path -LiteralPath $root).Path
        if ((Is-SamePath $root $out) -or (Is-UnderPath -Candidate $out -Parent $root)) {
            [System.Windows.Forms.MessageBox]::Show("For safety, choose an output folder outside the source folder."); return
        }
        New-Item -ItemType Directory -Force -Path $out | Out-Null
        $scanRoots = @($scanList.Items | ForEach-Object { [string]$_ })
        $protected = @($protectList.Items | ForEach-Object { [string]$_ })
        foreach ($s in $scanRoots) {
            foreach ($p in $protected) {
                if ((Is-UnderPath -Candidate $s -Parent $p) -or (Is-SamePath $s $p)) {
                    [System.Windows.Forms.MessageBox]::Show("A selected scan folder is inside a protected folder. Remove one of those selections."); return
                }
            }
        }
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        $rows   = New-Plan -Root $root -ScanFolders $scanRoots -ProtectedFolders $protected -OutDir $out -PreApprove $preBox.Checked
        $plan   = Join-Path $out "File_Review_Plan.csv"
        $report = Join-Path $out "File_Review_Report.html"
        $rows | Export-Csv -LiteralPath $plan -NoTypeInformation -Encoding UTF8
        Write-HtmlReport -Rows $rows -Path $report -Root $root -OutDir $out
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        [System.Windows.Forms.MessageBox]::Show("Scan complete.`nFiles found: $(@($rows).Count)`n`nPlan: $plan`nReport: $report`n`nOpen the CSV and set Approved=YES only for files you want to organise. Default Action is COPY.")
        Start-Process $out
    } catch {
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        [System.Windows.Forms.MessageBox]::Show("Scan failed:`n$($_ | Out-String)", "File Organizer Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
})
$tabOrg.Controls.Add($scanBtn)

$applyBtn = New-Button "APPLY APPROVED PLAN" 245 497 210 36
$applyBtn.Add_Click({
    try {
        $root = $rootBox.Text.Trim()
        if (!$root -or !(Test-Path -LiteralPath $root -PathType Container)) {
            [System.Windows.Forms.MessageBox]::Show("Set the Main folder (source) first. Apply only touches files inside it, which protects you from edited or tampered CSV files."); return
        }
        $root = (Resolve-Path -LiteralPath $root).Path
        $open = New-Object System.Windows.Forms.OpenFileDialog
        $open.Filter = "CSV plan (*.csv)|*.csv"
        $open.Title  = "Select the reviewed File_Review_Plan.csv"
        if ($open.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $dest = $destBox.Text.Trim()
        if (!$dest) { $dest = Show-FolderPicker "Choose destination for organised files" }
        if (!$dest) { return }
        $confirm = [System.Windows.Forms.MessageBox]::Show("Only rows with Approved=YES (and inside the main folder) will be processed. COPY copies to the output folder, MOVE moves there, RENAME renames the file in its own folder. Continue?", "Confirm apply", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
        if ($confirm -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        $protected = @($protectList.Items | ForEach-Object { [string]$_ })
        $res = Apply-ApprovedPlan -CsvPath $open.FileName -DestinationRoot $dest -ProtectedFolders $protected -AllowedRoot $root
        if ($res.Approved -eq 0) {
            [System.Windows.Forms.MessageBox]::Show("Rows read: $($res.Total)`nRows with Approved=YES: 0`n`nNothing was processed. Open the CSV, type YES in the Approved column for the files you want, SAVE as CSV, then run Apply again.")
        } else {
            [System.Windows.Forms.MessageBox]::Show("Rows read: $($res.Total)`nApproved: $($res.Approved)`nDone: $($res.Done)`nSkipped/failed: $($res.Failed)`n`nLog: $($res.Log)")
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Apply failed:`n$($_ | Out-String)", "File Organizer Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
})
$tabOrg.Controls.Add($applyBtn)

$inPlaceBox = New-Object System.Windows.Forms.CheckBox
$inPlaceBox.Text = "Rename images in their SAME folder (no copy)"
$inPlaceBox.Location = New-Object System.Drawing.Point(480, 530)
$inPlaceBox.Size = New-Object System.Drawing.Size(260, 24)
$inPlaceBox.Checked = $true
$tabOrg.Controls.Add($inPlaceBox)

# ---- Image naming (any provider) ----
$tabOrg.Controls.Add((New-Label "API key (only used to name IMAGES; images are sent to the selected provider):" 18 565 650 22))
$keyBox = New-Object System.Windows.Forms.TextBox
$keyBox.Location = New-Object System.Drawing.Point(18, 591)
$keyBox.Size = New-Object System.Drawing.Size(420, 25)
$keyBox.UseSystemPasswordChar = $true
$tabOrg.Controls.Add($keyBox)

$tabOrg.Controls.Add((New-Label "Provider" 18 625 150 20))
$tabOrg.Controls.Add((New-Label "Model (editable)" 300 625 150 20))
$tabOrg.Controls.Add((New-Label "Base URL (OpenAI-compatible only)" 18 680 320 20))

$provBox = New-Object System.Windows.Forms.ComboBox
$provBox.DropDownStyle = "DropDownList"
[void]$provBox.Items.AddRange(@($Providers | ForEach-Object { $_.Label }))
$provBox.Location = New-Object System.Drawing.Point(18, 648)
$provBox.Size = New-Object System.Drawing.Size(270, 25)
$tabOrg.Controls.Add($provBox)

$modelBox = New-Object System.Windows.Forms.TextBox
$modelBox.Location = New-Object System.Drawing.Point(300, 648)
$modelBox.Size = New-Object System.Drawing.Size(415, 25)
$tabOrg.Controls.Add($modelBox)

$baseBox = New-Object System.Windows.Forms.TextBox
$baseBox.Location = New-Object System.Drawing.Point(18, 703)
$baseBox.Size = New-Object System.Drawing.Size(697, 25)
$tabOrg.Controls.Add($baseBox)

$tip = New-Label "Any key works: pick a preset or 'Custom'. Keys stay in memory and are never saved." 18 735 700 38
$tabOrg.Controls.Add($tip)

$provBox.Add_SelectedIndexChanged({
    $p = $Providers[$provBox.SelectedIndex]
    $modelBox.Text = $p.Model
    $baseBox.Text  = $p.Base
    $baseBox.ReadOnly = ($p.Type -ne "OpenAI")
    if ($baseBox.ReadOnly) { $baseBox.BackColor = $script:InputLocked } else { $baseBox.BackColor = $script:InputBack }
    $envKey = ""
    foreach ($e in $p.Env) {
        $v = [Environment]::GetEnvironmentVariable($e)
        if ($v) { $envKey = $v; break }
    }
    $keyBox.Text = [string]$envKey
})
$provBox.SelectedIndex = 0

$nameBtn = New-Button "SUGGEST IMAGE NAMES" 455 587 210 34
$nameBtn.Add_Click({
    try {
        $key = $keyBox.Text.Trim()
        $prov = $Providers[$provBox.SelectedIndex]
        $provider = $prov.Type
        $model = $modelBox.Text.Trim()
        $baseUrl = $baseBox.Text.Trim()
        if (!$model) { [System.Windows.Forms.MessageBox]::Show("Enter a model name."); return }
        if ($provider -eq "OpenAI") {
            if (!$baseUrl) { [System.Windows.Forms.MessageBox]::Show("Enter the base URL."); return }
            if (!(Test-SafeEndpoint $baseUrl)) {
                [System.Windows.Forms.MessageBox]::Show("For your safety the base URL must start with https:// (http:// is allowed only for localhost). Your key will not be sent."); return
            }
        }
        if (!$key -and !$prov.KeyOptional) { [System.Windows.Forms.MessageBox]::Show("Enter your API key first."); return }
        $open = New-Object System.Windows.Forms.OpenFileDialog
        $open.Filter = "CSV plan (*.csv)|*.csv"
        $open.Title  = "Select File_Review_Plan.csv"
        if ($open.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
        $rows = @(Import-Csv -LiteralPath $open.FileName -Encoding UTF8 -Header Approved,Action,SourcePath,FileName,Category,SizeKB,Modified,NewName | Select-Object -Skip 1)
        $rootNow = $rootBox.Text.Trim()
        $targets = @($rows | Where-Object { $_.Category -eq 'Images' -and !($_.NewName) -and
            ([System.IO.Path]::GetExtension($_.SourcePath).ToLower() -in '.jpg','.jpeg','.png','.gif','.bmp','.webp') -and
            (!$rootNow -or (Is-UnderPath -Candidate $_.SourcePath -Parent $rootNow)) })
        if ($targets.Count -eq 0) { [System.Windows.Forms.MessageBox]::Show("No unnamed images found in this plan (inside the main folder)."); return }
        $ask = [System.Windows.Forms.MessageBox]::Show("$($targets.Count) images will be sent (resized) to the selected provider ($($provBox.Text)) to suggest names. Nothing is renamed yet; names go into the NewName column for you to review. Continue?", "Send images to the selected provider?", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($ask -ne [System.Windows.Forms.DialogResult]::Yes) { return }

        $used = @{}
        foreach ($r in $rows) { if ($r.NewName) { $used[($r.Category + '|' + $r.NewName).ToLower()] = $true } }
        $done = 0; $fail = 0; $i = 0; $stop = $false; $lastErr = ""
        $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
        foreach ($r in $targets) {
            $i++
            $form.Text = "Naming images $i / $($targets.Count)..."
            [System.Windows.Forms.Application]::DoEvents()
            try {
                if (!(Test-Path -LiteralPath $r.SourcePath -PathType Leaf)) { throw "Source missing" }
                $n = Get-ImageName -Path $r.SourcePath -ApiKey $key -Provider $provider -Model $model -BaseUrl $baseUrl
                $base = $n; $k = 2
                while ($used.ContainsKey(("Images|" + $base).ToLower())) { $base = "{0}_{1}" -f $n, $k; $k++ }
                $used[("Images|" + $base).ToLower()] = $true
                $r.NewName = $base
                if ($inPlaceBox.Checked) { $r.Action = 'RENAME' }
                $done++
            } catch {
                $fail++
                if ($_.Exception.Message -match '401|403|authentication|invalid x-api-key|API key not valid|Incorrect API key') { $stop = $true; $lastErr = $_.Exception.Message; break } else { $lastErr = $_.Exception.Message }
            }
        }
        $form.Text = "Safe File Organizer"
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $outCsv = Join-Path (Split-Path -Parent $open.FileName) "File_Review_Plan_named.csv"
        $rows | Select-Object Approved,Action,SourcePath,FileName,Category,SizeKB,Modified,NewName |
            Export-Csv -LiteralPath $outCsv -NoTypeInformation -Encoding UTF8
        $msg = "Named: $done`nFailed/skipped: $fail`n`nSaved: $outCsv`n`nReview the NewName column, then use APPLY with this file.`nRows with Action=RENAME are renamed in their own folder."
        if ($stop) { $msg = "API key was rejected. Check the key.`n`n" + $msg } elseif ($fail -gt 0 -and $lastErr) { $msg += "`n`nLast error: " + $lastErr.Substring(0, [Math]::Min(300, $lastErr.Length)) }
        [System.Windows.Forms.MessageBox]::Show($msg)
        Start-Process (Split-Path -Parent $outCsv)
    } catch {
        $form.Text = "Safe File Organizer"
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        [System.Windows.Forms.MessageBox]::Show("Naming failed:`n$($_ | Out-String)", "File Organizer Error", [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
})
$tabOrg.Controls.Add($nameBtn)

# =====================================================================
#  Default / Manual behaviour
# =====================================================================
function Set-Fields($d) {
    $rootBox.Text = [string]$d.Source
    $destBox.Text = [string]$d.Output
    $scanList.Items.Clear()
    foreach ($s in @($d.ScanFolders)) { if ($s) { [void]$scanList.Items.Add([string]$s) } }
    $protectList.Items.Clear()
    foreach ($s in @($d.ProtectedFolders)) { if ($s) { [void]$protectList.Items.Add([string]$s) } }
}

function Clear-Fields {
    $rootBox.Text = ""
    $destBox.Text = ""
    $scanList.Items.Clear()
    $protectList.Items.Clear()
}

$rbDefault.Add_CheckedChanged({
    if ($rbDefault.Checked) {
        Set-Fields $script:Settings
        if ($OutputFolder) { $destBox.Text = $OutputFolder }
        $saveDefBtn.Enabled = $true
        $resetDefBtn.Enabled = $true
    }
})
$rbManual.Add_CheckedChanged({
    if ($rbManual.Checked) {
        Clear-Fields
        $saveDefBtn.Enabled = $false
        $resetDefBtn.Enabled = $false
    }
})

$saveDefBtn.Add_Click({
    $root = $rootBox.Text.Trim()
    $out  = $destBox.Text.Trim()
    if ($root -and $out -and ((Is-SamePath $root $out) -or (Is-UnderPath -Candidate $out -Parent $root))) {
        [System.Windows.Forms.MessageBox]::Show("The output folder must be outside the main folder."); return
    }
    $script:Settings.Source = $root
    $script:Settings.Output = $out
    $script:Settings.ScanFolders = @($scanList.Items | ForEach-Object { [string]$_ })
    $script:Settings.ProtectedFolders = @($protectList.Items | ForEach-Object { [string]$_ })
    try {
        Save-Settings $script:Settings
        [System.Windows.Forms.MessageBox]::Show("Default folders saved.`n(API keys are never saved.)")
    } catch {
        [System.Windows.Forms.MessageBox]::Show("Could not save defaults:`n$($_.Exception.Message)")
    }
})

$resetDefBtn.Add_Click({
    $ask = [System.Windows.Forms.MessageBox]::Show("Replace your saved defaults with the original defaults (Downloads -> Documents\Organised_Files)?", "Reset defaults", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Question)
    if ($ask -ne [System.Windows.Forms.DialogResult]::Yes) { return }
    $orig = Get-OriginalDefaults
    $orig.ImagePath = $script:Settings.ImagePath
    $script:Settings = $orig
    Set-Fields $script:Settings
    try { Save-Settings $script:Settings } catch {}
})

# =====================================================================
#  Header image panel: fills the whole right-hand area, full photo visible
# =====================================================================
$picPanel = New-Object System.Windows.Forms.Panel
$picPanel.Location = New-Object System.Drawing.Point(760, 10)
$picPanel.Size = New-Object System.Drawing.Size(330, 810)
$picPanel.BackColor = [System.Drawing.Color]::Black
$form.Controls.Add($picPanel)

$pic = New-Object System.Windows.Forms.PictureBox
$pic.Dock = "Fill"
$pic.SizeMode = "StretchImage"               # the bitmap below is pre-cropped to the exact panel size
$pic.BackColor = [System.Drawing.Color]::Black
$picPanel.Controls.Add($pic)

# Script title, drawn over the top of the wallpaper
$picTitle = New-Object System.Windows.Forms.Label
$picTitle.Text = "Safe File Organizer"
$picTitle.Dock = "Top"
$picTitle.Height = 56
$picTitle.TextAlign = "MiddleCenter"
$picTitle.ForeColor = [System.Drawing.Color]::White
$picTitle.BackColor = [System.Drawing.Color]::Transparent
$picTitle.Font = New-Object System.Drawing.Font("Segoe UI", 16, [System.Drawing.FontStyle]::Bold)
$pic.Controls.Add($picTitle)

# Wallpaper style: fills the whole panel (no bars, no text). FocusX = which part of the photo to keep (0 = left, 1 = right)
function Get-CoverBitmap($img, [int]$w, [int]$h, [double]$focusX) {
    $scale = [math]::Max($w / [double]$img.Width, $h / [double]$img.Height)
    $dw = [int][math]::Ceiling($img.Width * $scale)
    $dh = [int][math]::Ceiling($img.Height * $scale)
    $dx = -[int]($dw * $focusX - $w / 2.0)
    $dx = [math]::Min(0, [math]::Max($w - $dw, $dx))
    $dy = [int](($h - $dh) / 2.0)
    $bmp = New-Object System.Drawing.Bitmap($w, $h)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.DrawImage($img, $dx, $dy, $dw, $dh)
    $g.Dispose()
    return $bmp
}

function Load-HeaderImage([string]$path) {
    try {
        if (!$path -or !(Test-Path -LiteralPath $path -PathType Leaf)) { return $false }
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $ms = New-Object System.IO.MemoryStream(,$bytes)
        $src = [System.Drawing.Image]::FromStream($ms)
        $pic.Image = Get-CoverBitmap $src $picPanel.Width $picPanel.Height 0.72
        $src.Dispose(); $ms.Dispose()
        return $true
    } catch { return $false }
}

# Fixed default wallpaper: header.png (or header.jpg) next to the script
$loaded = $false
foreach ($c in @((Join-Path $scriptDir "header.png"), (Join-Path $scriptDir "header.jpg"))) {
    if (Load-HeaderImage $c) { $loaded = $true; break }
}
if (-not $loaded) {
    $missing = New-Object System.Windows.Forms.Label
    $missing.Text = "Put header.png next to the script"
    $missing.Dock = "Fill"
    $missing.TextAlign = "MiddleCenter"
    $missing.ForeColor = [System.Drawing.Color]::White
    $picPanel.Controls.Add($missing)
}

# =====================================================================
#  Highlight the input boxes and fonts
# =====================================================================
foreach ($c in @($rootBox, $destBox, $keyBox, $modelBox, $baseBox)) {
    $c.Font = $script:InputFont
    $c.ForeColor = $script:InputFore
    $c.BackColor = $(if ($c.ReadOnly) { $script:InputLocked } else { $script:InputBack })
    $c.BorderStyle = "FixedSingle"
}
foreach ($c in @($scanList, $protectList)) {
    $c.Font = $script:InputFont
    $c.ForeColor = $script:InputFore
    $c.BackColor = $script:InputBack
    $c.BorderStyle = "FixedSingle"
}
$provBox.Font = $script:InputFont
$provBox.ForeColor = $script:InputFore
$provBox.BackColor = $script:InputBack
$provBox.FlatStyle = "Flat"
foreach ($c in $tabOrg.Controls) {
    if ($c -is [System.Windows.Forms.Label] -and $c -ne $info) {
        $c.Font = $script:LabelFont
        $c.ForeColor = $script:LabelFore
    }
}
$info.Font = $script:LabelFont
foreach ($c in @($scanBtn, $applyBtn, $nameBtn)) { $c.Font = $script:LabelFont }

# ---- Start in Default mode ----
$rbDefault.Checked = $true

$form.Add_Shown({ $form.Activate() })
[void]$form.ShowDialog()
