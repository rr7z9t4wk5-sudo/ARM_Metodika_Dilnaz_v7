param(
    [string]$Mode = "to_access",
    [string]$ProjectDir = $PSScriptRoot
)
$ErrorActionPreference = "SilentlyContinue"
$BridgeDir = Join-Path $ProjectDir "access_bridge"
$AccdbPath = Join-Path $ProjectDir "data\Database111.accdb"
if (-not (Test-Path $AccdbPath)) {
    $AccdbPath = Join-Path $ProjectDir "data\ARM_Secretary.accdb"
}
if (-not (Test-Path $AccdbPath)) { exit 0 }

$ConnStr = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=$AccdbPath;"
$Conn = New-Object -ComObject ADODB.Connection
try {
    $Conn.Open($ConnStr)
    $Tables = @("kafedralar","oqytushylar","pander","zhukteme_bolinisi","metod_zhospar","oku_materialdary","bekitu_merzimi")
    if ($Mode -eq "to_access") {
        foreach ($tbl in $Tables) {
            $jsonFile = Join-Path $BridgeDir "$tbl.json"
            if (Test-Path $jsonFile) {
                $rows = Get-Content $jsonFile -Raw -Encoding UTF8 | ConvertFrom-Json
                try { $Conn.Execute("DELETE FROM [$tbl]") | Out-Null } catch {}
                foreach ($r in $rows) {
                    $props = $r.PSObject.Properties | Where-Object { $_.Name -ne "id" }
                    $cols = ($props | ForEach-Object { "[$($_.Name)]" }) -join ", "
                    $vals = ($props | ForEach-Object {
                        if ($null -eq $_.Value -or $_.Value -eq "") { "NULL" }
                        elseif ($_.Value -is [int] -or $_.Value -is [long] -or $_.Value -is [double]) { "$($_.Value)" }
                        else { "'" + ($_.Value.ToString().Replace("'", "''")) + "'" }
                    }) -join ", "
                    try { $Conn.Execute("INSERT INTO [$tbl] ($cols) VALUES ($vals)") | Out-Null } catch {}
                }
            }
        }
    } elseif ($Mode -eq "from_access") {
        foreach ($tbl in $Tables) {
            try {
                $Rs = New-Object -ComObject ADODB.Recordset
                $Rs.Open("SELECT * FROM [$tbl]", $Conn)
                $out = @()
                while (-not $Rs.EOF) {
                    $obj = @{}
                    for ($i = 0; $i -lt $Rs.Fields.Count; $i++) {
                        $f = $Rs.Fields.Item($i)
                        $obj[$f.Name] = $f.Value
                    }
                    $out += [PSCustomObject]$obj
                    $Rs.MoveNext()
                }
                $Rs.Close()
                if ($out.Count -gt 0) {
                    $out | ConvertTo-Json -Depth 5 | Set-Content (Join-Path $BridgeDir "$tbl.json") -Encoding UTF8
                }
            } catch {}
        }
    }
    $Conn.Close()
} catch {}
