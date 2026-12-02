"""Verifica sintaxe PS 5 e serialização CSV sem precisar de Jet/ACE."""

import csv
import os
import subprocess
import tempfile
import unittest
from pathlib import Path


@unittest.skipUnless(os.name == "nt", "Windows PowerShell indisponível")
class PowerShellContract(unittest.TestCase):
    def test_script_parser_and_real_csv_serialization(self):
        powershell = Path(os.environ.get("WINDIR", r"C:\Windows")) / "SysWOW64/WindowsPowerShell/v1.0/powershell.exe"
        if not powershell.is_file():
            self.skipTest("Windows PowerShell x86 não instalado")
        source = Path(__file__).resolve().parents[1] / "pre_ingesta/extract_mdb.ps1"
        harness = r'''param($SourceScript, $OutputPath)
$ErrorActionPreference = 'Stop'
$tokens = $null
$errors = $null
$ast = [System.Management.Automation.Language.Parser]::ParseFile($SourceScript, [ref]$tokens, [ref]$errors)
if ($errors.Count) { throw ($errors | Out-String) }
$function = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Export-TableCsv' }, $true)
. ([scriptblock]::Create($function.Extent.Text))
$culture = [System.Globalization.CultureInfo]::InvariantCulture
[Threading.Thread]::CurrentThread.CurrentCulture = 'pt-BR'
$table = New-Object System.Data.DataTable
[void]$table.Columns.Add('ID', [string])
[void]$table.Columns.Add('Texto', [string])
[void]$table.Columns.Add('Precisao', [decimal])
[void]$table.Columns.Add('Nulo', [string])
[void]$table.Columns.Add('OLE', [byte[]])
[void]$table.Columns.Add('Data', [datetime])
[void]$table.Columns.Add('Ativo', [bool])
Export-TableCsv $table "$OutputPath.empty"
[void]$table.Rows.Add('001', "comma, quote `" and`nnewline", [decimal]::Parse('1234567890.123456789', $culture),
                      [DBNull]::Value, [byte[]](0, 255), [datetime]'2026-08-30', $true)
Export-TableCsv $table $OutputPath
'''
        with tempfile.TemporaryDirectory() as scratch:
            path = Path(scratch) / "harness.ps1"
            output = Path(scratch) / "out.csv"
            path.write_text(harness, encoding="ascii")
            result = subprocess.run([str(powershell), "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(path), str(source), str(output)], capture_output=True)
            self.assertEqual(result.returncode, 0, result.stderr.decode("utf-8", errors="backslashreplace"))
            with output.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.reader(stream))
            self.assertEqual(rows[0], ["ID", "Texto", "Precisao", "Nulo", "OLE", "Data", "Ativo"])
            self.assertEqual(rows[1], ["001", 'comma, quote " and\nnewline', "1234567890.123456789", "",
                                       "System.Byte[]", "2026-08-30T00:00:00.0000000", "true"])
            with Path(str(output) + ".empty").open(encoding="utf-8-sig", newline="") as stream:
                self.assertEqual(list(csv.reader(stream)), [rows[0]])
