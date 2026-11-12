# Dump the results of SQL queries on an Access database to CSV files, read-only, via 32-bit DAO.
#
# Called by sellthrough/sources/mcx.py through the 32-bit Windows PowerShell
# (C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe), because only the 32-bit Access
# database engine (DAO.DBEngine.120) is installed on MPM's PCs. mcx.py passes this script as an
# -EncodedCommand script block rather than with -File, so the PowerShell execution policy (which
# applies to script files only) cannot block it.
#
# Parameters:
#   DbPath    path of the .accdb to read (mcx.py passes a temporary COPY, never the original)
#   OutDir    folder for the CSV files
#   QueryFile JSON object {"name": "SELECT ...", ...}; each query is written to <OutDir>\<name>.csv
#
# CSV format: UTF-8, header row, every field double-quoted. Dates as yyyy-MM-dd (or
# yyyy-MM-dd HH:mm:ss when there is a time part), numbers in invariant culture, Null as empty.
#
# Speed: rows are fetched in blocks with Recordset.GetRows (one COM call per block) and turned
# into CSV text by a small C# helper compiled with Add-Type (.NET Framework ships with Windows).
# A plain PowerShell loop managed ~300 rows/s, far too slow for the ~100k-row sales result.
# Letting the engine write the CSV (SELECT INTO [Text;...]) was tried too: the Access engine on
# MPM's PC refuses every external format ("Operation is not supported for this type of object").
param(
    [Parameter(Mandatory = $true)][string]$DbPath,
    [Parameter(Mandatory = $true)][string]$OutDir,
    [Parameter(Mandatory = $true)][string]$QueryFile
)

$ErrorActionPreference = 'Stop'

Add-Type -Language CSharp -TypeDefinition @'
using System;
using System.Globalization;
using System.Text;
public static class DaoCsv {
    static string Fmt(object v) {
        if (v == null || v is DBNull) return "";
        if (v is DateTime) {
            DateTime d = (DateTime)v;
            return d.TimeOfDay.Ticks == 0 ? d.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                                          : d.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        }
        if (v is bool) return ((bool)v) ? "-1" : "0";
        IFormattable f = v as IFormattable;
        if (f != null) return f.ToString(null, CultureInfo.InvariantCulture);
        return v.ToString();
    }
    static void Quote(StringBuilder sb, string s) {
        sb.Append('"').Append(s.Replace("\"", "\"\"")).Append('"');
    }
    // block is GetRows' [field, row] array.
    public static string Rows(object[,] block) {
        StringBuilder sb = new StringBuilder();
        int nf = block.GetLength(0), nr = block.GetLength(1);
        for (int r = 0; r < nr; r++) {
            for (int f = 0; f < nf; f++) {
                if (f > 0) sb.Append(',');
                Quote(sb, Fmt(block[f, r]));
            }
            sb.Append("\r\n");
        }
        return sb.ToString();
    }
    public static string Header(string[] names) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < names.Length; i++) { if (i > 0) sb.Append(','); Quote(sb, names[i]); }
        return sb.Append("\r\n").ToString();
    }
}
'@

$engine = $null
$database = $null
try {
    $queries = Get-Content -LiteralPath $QueryFile -Raw -Encoding UTF8 | ConvertFrom-Json
    $engine = New-Object -ComObject DAO.DBEngine.120
    # OpenDatabase(name, exclusive, readOnly): shared, READ-ONLY.
    $database = $engine.OpenDatabase($DbPath, $false, $true)

    foreach ($prop in $queries.PSObject.Properties) {
        # 4 = dbOpenSnapshot (static, read-only copy of the result).
        $rs = $database.OpenRecordset([string]$prop.Value, 4)
        $path = Join-Path $OutDir ($prop.Name + '.csv')
        $writer = New-Object System.IO.StreamWriter($path, $false, (New-Object System.Text.UTF8Encoding($false)))
        try {
            $names = [string[]]@(foreach ($fld in $rs.Fields) { $fld.Name })
            $writer.Write([DaoCsv]::Header($names))
            while (-not $rs.EOF) {
                $writer.Write([DaoCsv]::Rows($rs.GetRows(20000)))
            }
        }
        finally {
            $writer.Close()
            $rs.Close()
        }
    }
}
catch {
    [Console]::Error.WriteLine("mcx_access_dump failed: " + $_.Exception.Message)
    exit 2
}
finally {
    if ($null -ne $database) { $database.Close() }
    if ($null -ne $engine) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($engine) }
}
exit 0
