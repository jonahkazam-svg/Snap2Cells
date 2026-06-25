# Snap2Cells - vision brain
# Takes a PNG of a financial report/table, asks an OpenAI vision model to
# transcribe it into structured data, and writes a clean TAB-delimited result
# file that the Excel add-in reads back and lays into cells.
#
#   powershell -ExecutionPolicy Bypass -File extract.ps1 -Img in.png -Out out.tsv
#
# Output file (UTF-8, tab-delimited), one record per line:
#   #UNITS  <scale/currency note or empty>
#   #TITLE  <statement title or empty>
#   #COLS   <colHeader1> <colHeader2> ...
#   #ROW    <bold 0/1> <indent#> <label> <v1> <v2> ...
#   #LOW    <rowIdx 0-based> <colIdx 0-based among values>     (repeatable)
#   #ERROR  <message>                                          (only on failure)
param(
  [Parameter(Mandatory=$true)][string]$Img,
  [Parameter(Mandatory=$true)][string]$Out,
  [string]$Model = $(if($env:SNAP_MODEL){$env:SNAP_MODEL}else{"gpt-4o"})
)
$ErrorActionPreference = "Stop"
$enc = New-Object System.Text.UTF8Encoding($false)

function Write-Err($msg){
  [IO.File]::WriteAllText($Out, "#ERROR`t" + ($msg -replace "\s+"," "), $enc)
  exit 1
}

# --- resolve API key: env var OPENAI_API_KEY -> %APPDATA%\Snap2Cells\key.txt ---
# (key.txt is written by the add-in's 'API Key' ribbon button)
function Get-Key {
  if($env:OPENAI_API_KEY){ return $env:OPENAI_API_KEY.Trim() }
  $kf = Join-Path $env:APPDATA "Snap2Cells\key.txt"
  if(Test-Path $kf){ $k = (Get-Content $kf -Raw).Trim(); if($k){ return $k } }
  return $null
}

try {
  if(-not (Test-Path $Img)){ Write-Err "Image not found: $Img" }
  $key = Get-Key
  if(-not $key){ Write-Err "No OpenAI API key. Set one with the add-in's 'API Key' button, or set OPENAI_API_KEY." }

  $bytes = [IO.File]::ReadAllBytes($Img)
  $b64   = [Convert]::ToBase64String($bytes)
  $dataUrl = "data:image/png;base64," + $b64

  $schema = '{"title":string,"units":string,"columns":[string],"rows":[{"label":string,"indent":number,"total":boolean,"values":[string]}],"low_confidence":["r,c"],"notes":string}'

  $sys = @"
You are a meticulous financial-data extraction engine. The image is a screenshot of a financial report or table (income statement, balance sheet, cash flow, cap table, KPI/metrics table, etc.). Transcribe it into structured data with ZERO hallucination.

Rules:
1. Preserve the EXACT row order and the EXACT line-item labels as printed.
2. Preserve the column order. Column headers are usually periods (years, quarters, "FY23") or entity names. If the table has a blank top-left corner, the first data column is the row labels - do not invent a header for it.
3. For each numeric cell output a clean machine number: convert parentheses to a leading minus sign, strip thousands separators and currency symbols. Keep a trailing % for percentages (e.g. "34.2%"). Output empty string for a blank cell. Output non-numeric markers verbatim as text (e.g. "-", "N/A", "NM", "n/m").
4. Do NOT compute, infer, round, or fill missing values. Transcribe only what is visibly printed. If a digit is genuinely unreadable, give your best read and add its position to low_confidence.
5. Capture the units/scale note if present (e.g. "$ in millions", "in thousands except per share data").
6. For each row set indent (0 = top level, 1 = indented sub-item, ...) and total = true if the row is a bold/subtotal/total line.
7. low_confidence is a list of "r,c" strings where r is the 0-based row index in rows[] and c is the 0-based index within that row's values[].

Respond ONLY with a single JSON object of this exact shape (no prose, no markdown):
$schema
"@

  $userText = "Extract this financial table into the JSON object. Be exact and conservative."

  $useReasoning = ($Model -like 'gpt-5*' -or $Model -like 'o1*' -or $Model -like 'o3*')
  $body = [ordered]@{
    model = $Model
    messages = @(
      @{ role='system'; content=$sys },
      @{ role='user'; content=@(
          @{ type='text'; text=$userText },
          @{ type='image_url'; image_url=@{ url=$dataUrl; detail='high' } }
      )}
    )
    response_format = @{ type='json_object' }
  }
  if($useReasoning){ $body.max_completion_tokens = 6000; $body.reasoning_effort = 'medium' }
  else            { $body.max_tokens = 6000; $body.temperature = 0 }

  $payload = ($body | ConvertTo-Json -Depth 20)
  $pf = Join-Path $env:TEMP ("snap_req_" + [Guid]::NewGuid().ToString("N") + ".json")
  [IO.File]::WriteAllText($pf, $payload, $enc)

  $resp = & curl.exe -s --max-time 180 "https://api.openai.com/v1/chat/completions" `
            -H ("Authorization: Bearer " + $key) -H "Content-Type: application/json" -d ("@" + $pf)
  Remove-Item $pf -ErrorAction SilentlyContinue

  $j = $null; try { $j = $resp | ConvertFrom-Json } catch { Write-Err ("Bad API response: " + ([string]$resp).Substring(0,[Math]::Min(300,([string]$resp).Length))) }
  if($j.error){ Write-Err ("API error: " + $j.error.message) }
  if(-not $j.choices){ Write-Err "API returned no choices (timeout or auth?)." }

  $content = [string]$j.choices[0].message.content
  if(-not $content){ Write-Err "Model returned empty content." }

  $data = $null; try { $data = $content | ConvertFrom-Json } catch {
    # strip code fences if the model added them despite json mode
    $c2 = $content -replace '(?s)^.*?\{','{' -replace '(?s)\}[^}]*$','}'
    try { $data = $c2 | ConvertFrom-Json } catch { Write-Err "Could not parse model JSON." }
  }

  # --- emit clean TSV ---
  $sb = New-Object System.Text.StringBuilder
  function AddLine($s){ [void]$sb.Append($s); [void]$sb.Append("`n") }
  function Clean($s){ ([string]$s) -replace "`t"," " -replace "`r"," " -replace "`n"," " }

  $units = if($data.units){ Clean $data.units } else { "" }
  $title = if($data.title){ Clean $data.title } else { "" }
  AddLine ("#UNITS`t" + $units)
  AddLine ("#TITLE`t" + $title)

  $cols = @(); if($data.columns){ $cols = @($data.columns | ForEach-Object { Clean $_ }) }
  AddLine ("#COLS`t" + ($cols -join "`t"))

  $ncol = $cols.Count
  $ri = 0
  foreach($row in @($data.rows)){
    $label = Clean $row.label
    $bold  = if($row.total){ 1 } else { 0 }
    $ind   = if($row.indent -ne $null){ [int]$row.indent } else { 0 }
    $vals  = @(); if($row.values){ $vals = @($row.values | ForEach-Object { Clean $_ }) }
    if($ncol -gt 0){
      if($vals.Count -lt $ncol){ $vals += ,("") * ($ncol - $vals.Count) }
      elseif($vals.Count -gt $ncol){ $vals = $vals[0..($ncol-1)] }
    }
    AddLine ("#ROW`t" + $bold + "`t" + $ind + "`t" + $label + "`t" + ($vals -join "`t"))
    $ri++
  }

  if($data.low_confidence){
    foreach($lc in @($data.low_confidence)){
      if([string]$lc -match '^\s*(\d+)\s*,\s*(\d+)\s*$'){ AddLine ("#LOW`t" + $Matches[1] + "`t" + $Matches[2]) }
    }
  }

  [IO.File]::WriteAllText($Out, $sb.ToString(), $enc)
}
catch {
  Write-Err ("extract.ps1 failed: " + $_.Exception.Message)
}
