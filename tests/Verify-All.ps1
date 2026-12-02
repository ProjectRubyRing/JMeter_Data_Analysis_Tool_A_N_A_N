#requires -Version 5.1
<#
.SYNOPSIS
    End-to-End Verification Suite for AuroraCsvAnalyzer.ps1 and Run_AuroraCsvAnalyzer.bat
#>
param([switch]$PortableOnly)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$rootDir  = Split-Path -Parent $PSScriptRoot
$batPath  = Join-Path $rootDir 'Run_AuroraCsvAnalyzer.bat'
$ps1Path  = Join-Path $rootDir 'AuroraCsvAnalyzer.ps1'
$workDir  = Join-Path ([System.IO.Path]::GetTempPath()) ("AuroraAnalyzerVerify_" + [Guid]::NewGuid().ToString('N').Substring(0, 8))
$testRegRoot = 'HKCU:\Software\mmatsubara_verify_tmp_' + [Guid]::NewGuid().ToString('N')

$passCount = 0
$failCount = 0

function Assert-True {
    param([bool]$Condition, [string]$Message)
    if ($Condition) {
        $script:passCount++
        Write-Host "  [PASS] $Message" -ForegroundColor Green
    }
    else {
        $script:failCount++
        Write-Host "  [FAIL] $Message" -ForegroundColor Red
    }
}

function Get-IndexSheetRows([string]$Path) {
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        function Read-Part([string]$Name) {
            $reader = [IO.StreamReader]::new($zip.GetEntry($Name).Open())
            try { return [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
        }
        $wb = Read-Part 'xl/workbook.xml'
        $sheet = $wb.workbook.sheets.sheet | Where-Object name -ceq '09_インデックス・統計設定'
        $rid = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $rels = Read-Part 'xl/_rels/workbook.xml.rels'
        $target = ($rels.Relationships.Relationship | Where-Object Id -ceq $rid).Target
        $part = [Uri]::new([Uri]'http://workbook/xl/workbook.xml', $target).AbsolutePath.TrimStart('/')
        $xml = Read-Part $part
        $strings = @()
        if ($null -ne $zip.GetEntry('xl/sharedStrings.xml')) {
            $strings = @((Read-Part 'xl/sharedStrings.xml').DocumentElement.ChildNodes | ForEach-Object { $_.InnerText })
        }
        foreach ($row in $xml.worksheet.sheetData.row) {
            if ([int]$row.r -lt 5) { continue }
            $cells = @{}
            foreach ($cell in $row.c) {
                $col = $cell.r -replace '\d+$', ''
                $cells[$col] = if ($cell.GetAttribute('t') -eq 's') { $strings[[int]$cell.v] } else { $cell.InnerText }
            }
            $cells
        }
    }
    finally { $zip.Dispose() }
}

function Assert-ReadOnlyQueries([string[]]$Queries, [string]$Mode) {
    $unexpected = @($Queries | Where-Object {
        $_ -notin 'SET NAMES utf8mb4', 'SET SESSION TRANSACTION READ ONLY' -and ($_ -notmatch '^(SELECT |SHOW )' -or $_.Contains(';'))
    })
    Assert-True ($Queries[0] -eq 'SET NAMES utf8mb4' -and $Queries[1] -eq 'SET SESSION TRANSACTION READ ONLY' -and $unexpected.Count -eq 0) "$Mode sets read-only before reading and issues only SELECT and SHOW afterwards"
}

function Get-ContentSha256 {
    param([Parameter(Mandatory = $true)][string]$LiteralPath)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $stream = [System.IO.File]::Open($LiteralPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        return ([System.BitConverter]::ToString($sha.ComputeHash($stream))).Replace('-', '')
    }
    finally {
        $stream.Dispose()
        $sha.Dispose()
    }
}

try {
    New-Item -ItemType Directory -Path $workDir -Force | Out-Null
    Write-Host "=== 1. Encoding & Syntax Checks ===" -ForegroundColor Cyan

    $ps1Bytes = [System.IO.File]::ReadAllBytes($ps1Path)
    Assert-True ($ps1Bytes.Length -ge 3 -and $ps1Bytes[0] -eq 0xEF -and $ps1Bytes[1] -eq 0xBB -and $ps1Bytes[2] -eq 0xBF) "AuroraCsvAnalyzer.ps1 has UTF-8 BOM (required for PowerShell 5.1 Japanese strings)"

    $batBytes = [System.IO.File]::ReadAllBytes($batPath)
    Assert-True (-not ($batBytes.Length -ge 3 -and $batBytes[0] -eq 0xEF -and $batBytes[1] -eq 0xBB -and $batBytes[2] -eq 0xBF)) "Run_AuroraCsvAnalyzer.bat has NO UTF-8 BOM (cmd.exe safe)"

    $tokens = $null; $parseErrors = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($ps1Path, [ref]$tokens, [ref]$parseErrors)
    Assert-True ($parseErrors.Count -eq 0) "AuroraCsvAnalyzer.ps1 parses with 0 PowerShell 5.1 syntax errors (found: $($parseErrors.Count))"
    if ($parseErrors.Count -gt 0) {
        foreach ($pe in $parseErrors) { Write-Host "    ParseError: $($pe.Message) at Line $($pe.Extent.StartLineNumber)" -ForegroundColor Red }
    }

    Write-Host "`n=== 2. Dot-Source & Embedded C# 5.0 Compilation ===" -ForegroundColor Cyan
    . $ps1Path
    Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'AuroraAnalyzer.MySql84Client').Type) "AuroraAnalyzer.MySql84Client compiled cleanly"
    Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'AuroraAnalyzer.OperationCancelState').Type) "AuroraAnalyzer.OperationCancelState compiled cleanly"
    Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'AuroraAnalyzer.BackgroundTaskLauncher').Type) "AuroraAnalyzer.BackgroundTaskLauncher compiled cleanly"
    Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'AuroraAnalyzer.CsvAnalysisEngine').Type) "AuroraAnalyzer.CsvAnalysisEngine compiled cleanly"
    Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'AuroraAnalyzer.DirectAnalysisSession').Type) "AuroraAnalyzer.DirectAnalysisSession compiled cleanly"
    Assert-True ($null -ne ([System.Management.Automation.PSTypeName]'AuroraAnalyzer.AnalysisComparisonEngine').Type) "AuroraAnalyzer.AnalysisComparisonEngine compiled cleanly"

    # Verify OLE color conversion (BGR!)
    $oleNavy = ConvertTo-ExcelOleColor '#1A2B4C'
    $oleBurg = ConvertTo-ExcelOleColor '#800020'
    $oleGray = ConvertTo-ExcelOleColor '#333333'
    Assert-True ($oleNavy -eq (0x1A + 0x2B * 256 + 0x4C * 65536)) "ConvertTo-ExcelOleColor('#1A2B4C') produces exact BGR ($oleNavy)"
    Assert-True ($oleBurg -eq (0x80 + 0x00 * 256 + 0x20 * 65536)) "ConvertTo-ExcelOleColor('#800020') produces exact BGR ($oleBurg)"
    Assert-True ($oleGray -eq (0x33 + 0x33 * 256 + 0x33 * 65536)) "ConvertTo-ExcelOleColor('#333333') produces exact BGR ($oleGray)"

    Write-Host "`n=== 3. A5:SQL Mk-2 portable DB list discovery ===" -ForegroundColor Cyan
    $listPath = Join-Path $workDir '接続先 [検証].a5dblist'
    $portableLines = @(
        '# A5:SQL Mk-2 Database list'
        '[DatabaseList]'
        '検証/東京=__ConnectionType=Internal;ProviderName=MySQL;ServerName=primary.example;Port=3307;Database="shop;east";UserName=user=qa;Password=********;__SSH=True;__SSHHostName=bastion.example;__SSHPort=2222;__SSHUserName=tester;__SSHKeyFile=keys\検証.pem;__SSHPassword=********;SSLMode=Verify_CA;SSLCACert=certs\ca.pem'
        '予備=ProviderName=MySQL;ServerName=second.example;Database=other;UserName=tester;__SSH=False;__SSHHostName=unused.example;UseSSL=False'
        '[Other]'
        'ignored=ServerName=other.example'
    )
    foreach ($enc in [Text.Encoding]::UTF8, [Text.UTF8Encoding]::new($false), [Text.Encoding]::Unicode, [Text.Encoding]::GetEncoding(932)) {
        [IO.File]::WriteAllLines($listPath, $portableLines, $enc)
        $dbs = @(Get-A5RegisteredDatabases -RegistryRoot '' -DbListPath $listPath)
        Assert-True ($dbs.Count -eq 2 -and $dbs[0].RegisteredName -ceq '検証/東京' -and $dbs[1].RegisteredName -ceq '予備') "Read Japanese aliases in file order ($($enc.WebName), BOM bytes=$($enc.GetPreamble().Length))"
    }
    $entry = $dbs[0]
    Assert-True ($entry.ServerName -eq 'primary.example' -and $entry.Port -eq 3307 -and $entry.Database -eq 'shop;east' -and $entry.UserName -ceq 'user=qa') "Portable DB endpoint and quoted or embedded delimiters are preserved"
    Assert-True ($entry.UseSshTunnel -and $entry.SshHost -eq 'bastion.example' -and $entry.SshPort -eq 2222 -and $entry.SshUser -eq 'tester' -and $entry.SshKeyFile -eq (Join-Path $workDir 'keys\検証.pem')) "Portable SSH settings and key path resolve against the list folder"
    Assert-True ($entry.SslMode -eq 'VerifyCA' -and $entry.SslCaCert -eq (Join-Path $workDir 'certs\ca.pem') -and -not $dbs[1].UseSshTunnel) "Portable certificate path and disabled SSH setting are respected"
    Assert-True ($entry.PlainPassword -eq '' -and $entry.SourceFile -eq $listPath -and $entry.SourceRegistry -eq '') "Exported password masks are never used for login"

    $otherList = Join-Path $workDir 'other.dblist'
    [IO.File]::WriteAllText($otherList, '[DatabaseList]')
    Assert-True (@(Get-A5RegisteredDatabases -RegistryRoot '' -DbListPath $otherList).Count -eq 0) "Empty exported DB list is valid and does not fall back to the registry"
    foreach ($invalid in @(
        @{ Text = "[Other]`nentry=ServerName=x"; Error = '\[DatabaseList\]' }
        @{ Text = "[DatabaseList]`ninvalid"; Error = '2 行目' }
        @{ Text = "[DatabaseList]`nDemo=Server=x;malformed-value"; Error = '2 行目' }
        @{ Text = "[DatabaseList]`nDemo=Server=x`ndemo=Server=y"; Error = '重複' }
    )) {
        [IO.File]::WriteAllText($otherList, $invalid.Text)
        $message = ''
        try { $null = Get-A5RegisteredDatabases -DbListPath $otherList }
        catch { $message = $_.Exception.Message }
        Assert-True ($message -match $invalid.Error -and $message.Contains($otherList) -and $message -notmatch 'malformed-value') "Invalid DB list reports its location without echoing connection data ($($invalid.Error))"
    }

    $portableForm = New-AnalyzerGuiForm -InitialA5DbListPath $listPath -InitialA5DbName '予備' -InitialRegistryRoot (Join-Path $workDir 'no-registry')
    try {
        $source = $portableForm.Controls.Find('A5Source', $true)[0]
        $names = $portableForm.Controls.Find('A5DbName', $true)[0]
        $hostField = $names.Parent.Controls | Where-Object Text -eq 'second.example'
        Assert-True ($source.Text -eq $listPath -and $names.Text -ceq '予備' -and $null -ne $hostField) "GUI loads the requested portable profile and host"
        $names.SelectedIndex = 0
        Assert-True ($hostField.Text -eq 'primary.example') "Changing the selected DB updates its connection"
        $source.SelectedIndex = 0
        Assert-True ($names.Items.Count -eq 0 -and $hostField.Text -eq '') "Switching to an empty source clears the previous connection"
        $source.SelectedIndex = 1
        Assert-True ($names.Items.Count -eq 2 -and $hostField.Text -eq 'second.example') "Switching back reloads the selected file"
        $passwordFields = @($names.Parent.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] -and $_.UseSystemPasswordChar })
        foreach ($field in $passwordFields) { $field.Text = [guid]::NewGuid().ToString() }
        $source.SelectedIndex = $source.Items.Add($otherList)
        Assert-True ($names.Items.Count -eq 0 -and $hostField.Text -eq '' -and @($passwordFields | Where-Object Text -ne '').Count -eq 0) "Invalid selections clear the previous endpoint and credentials"
    }
    finally { $portableForm.Dispose() }

    if (-not $PortableOnly) {
        Write-Host "`n=== A5:SQL Mk-2 Registry Discovery & SSH/SSL Connection String Parsing ===" -ForegroundColor Cyan
        $dsKey = Join-Path $testRegRoot 'A5M2(x64)\DataSources'
        New-Item -Path $dsKey -Force | Out-Null
        $sampleConn = '__ConnectionType=Internal;ProviderName=MySQL;ServerName=aurora-perf.cluster-xyz.ap-northeast-1.rds.amazonaws.com;Port=3306;Database=perf_shop;UserName=readonly_user;UseSSL=True;__UseSSH=True;__SSHHost=ec2-bastion.example.com;__SSHPort=2222;__SSHUser=ec2-user;__SSHKeyFile=C:\keys\bastion.pem'
        New-ItemProperty -Path $dsKey -Name 'Aurora_Perf_Prod' -Value $sampleConn -PropertyType String -Force | Out-Null
        $paramsSub = Join-Path $dsKey 'Aurora_Perf_Prod.params'
        New-Item -Path $paramsSub -Force | Out-Null
        New-ItemProperty -Path $paramsSub -Name 'Password' -Value ('A1B2C3D4' * 20) -PropertyType String -Force | Out-Null

        $foundDbs = @(Get-A5RegisteredDatabases -RegistryRoot $testRegRoot)
        Assert-True ($foundDbs.Count -eq 1) "Discovered test A5M2 DB entry from registry (count=$($foundDbs.Count))"
        $entry = $foundDbs[0]
        Assert-True ($entry.RegisteredName -eq 'Aurora_Perf_Prod') "RegisteredName matches"
        Assert-True ($entry.ServerName -eq 'aurora-perf.cluster-xyz.ap-northeast-1.rds.amazonaws.com') "Aurora ServerName parsed"
        Assert-True ($entry.Port -eq 3306 -and $entry.Database -eq 'perf_shop' -and $entry.UserName -eq 'readonly_user') "Port/Database/UserName parsed"
        Assert-True ($entry.UseSshTunnel -eq $true -and $entry.SshHost -eq 'ec2-bastion.example.com' -and $entry.SshPort -eq 2222 -and $entry.SshUser -eq 'ec2-user' -and $entry.SshKeyFile -eq 'C:\keys\bastion.pem') "SSH2 Tunnel EC2 bastion config parsed accurately"
        Assert-True ($entry.SslMode -eq 'Required') "MySQL SSLMode=Required parsed from UseSSL=True"
        Assert-True ($entry.PassIsEncrypted -eq $true -and $entry.PlainPassword -eq '') "Encrypted A5M2 password safely flagged and not treated as plaintext"

        # Also read real host A5M2 registry (read-only smoke check)
        $realDbs = @(Get-A5RegisteredDatabases)
        Assert-True ($realDbs.Count -ge 0) "Read-only discovery against real HKCU:\Software\mmatsubara succeeded ($($realDbs.Count) entries found)"
    }

    Write-Host "`n=== 4. Live MySQL 8.4.7 Wire Protocol Mock Server End-to-End Export Test ===" -ForegroundColor Cyan
    $mockServerCs = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace AuroraTestMock
{
    public class MockMySql84Server : IDisposable
    {
        private TcpListener _listener;
        private Thread _thread;
        private volatile bool _stop;
        private string _authMode; // "fast", "rsa", "native"
        private string _expectedPassword;
        private RSACryptoServiceProvider _rsa;
        private string _rsaPem;
        public int Port { get; private set; }
        public bool AuthSucceeded { get; private set; }
        public int QueriesServed { get; private set; }
        public int RowDelayMs { get; set; }
        public int DataRepeats { get; set; }
        public string RowEstimate { get; set; }
        public bool BinaryMemo { get; set; }
        public bool LimitMetadata { get; set; }
        public string LastError { get; private set; }
        private readonly object _sqlSync = new object();
        private readonly List<string> _executedSqls = new List<string>();

        public string[] GetExecutedSqls()
        {
            lock (_sqlSync) { return _executedSqls.ToArray(); }
        }

        public void ClearExecutedSqls()
        {
            lock (_sqlSync) { _executedSqls.Clear(); }
        }

        public int CountTableSelects(string tableName)
        {
            int count = 0;
            lock (_sqlSync)
            {
                for (int i = 0; i < _executedSqls.Count; i++)
                {
                    if (_executedSqls[i].IndexOf("SELECT * FROM", StringComparison.OrdinalIgnoreCase) >= 0 &&
                        _executedSqls[i].IndexOf(tableName, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        count++;
                    }
                }
            }
            return count;
        }

        public MockMySql84Server(string authMode, string expectedPassword)
        {
            _authMode = authMode;
            _expectedPassword = expectedPassword;
            DataRepeats = 1;
            RowEstimate = "3";
            _rsa = new RSACryptoServiceProvider(2048);
            _rsaPem = ExportPublicKeyPem(_rsa.ExportParameters(false));
            _listener = new TcpListener(IPAddress.Loopback, 0);
            _listener.Start();
            Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
            _thread = new Thread(RunLoop);
            _thread.IsBackground = true;
            _thread.Start();
        }

        private static string ExportPublicKeyPem(RSAParameters p)
        {
            byte[] modInt = DerInt(p.Modulus);
            byte[] expInt = DerInt(p.Exponent);
            byte[] rsaSeq = DerSeq(Concat(modInt, expInt));
            byte[] bitStr = DerBitString(rsaSeq);
            // rsaEncryption OID 1.2.840.113549.1.1.1 + NULL
            byte[] algId = new byte[] { 0x30, 0x0D, 0x06, 0x09, 0x2A, 0x86, 0x48, 0x86, 0xF7, 0x0D, 0x01, 0x01, 0x01, 0x05, 0x00 };
            byte[] spki = DerSeq(Concat(algId, bitStr));
            return "-----BEGIN PUBLIC KEY-----\n" + Convert.ToBase64String(spki) + "\n-----END PUBLIC KEY-----\n";
        }

        private static byte[] Concat(byte[] a, byte[] b)
        {
            byte[] r = new byte[a.Length + b.Length];
            Array.Copy(a, 0, r, 0, a.Length);
            Array.Copy(b, 0, r, a.Length, b.Length);
            return r;
        }
        private static byte[] DerLen(int len)
        {
            if (len < 128) return new byte[] { (byte)len };
            if (len < 256) return new byte[] { 0x81, (byte)len };
            return new byte[] { 0x82, (byte)(len >> 8), (byte)(len & 0xFF) };
        }
        private static byte[] DerWrap(byte tag, byte[] content)
        {
            byte[] l = DerLen(content.Length);
            byte[] r = new byte[1 + l.Length + content.Length];
            r[0] = tag;
            Array.Copy(l, 0, r, 1, l.Length);
            Array.Copy(content, 0, r, 1 + l.Length, content.Length);
            return r;
        }
        private static byte[] DerSeq(byte[] content) { return DerWrap(0x30, content); }
        private static byte[] DerBitString(byte[] content)
        {
            byte[] b = new byte[content.Length + 1];
            b[0] = 0x00;
            Array.Copy(content, 0, b, 1, content.Length);
            return DerWrap(0x03, b);
        }
        private static byte[] DerInt(byte[] val)
        {
            if (val[0] >= 0x80)
            {
                byte[] padded = new byte[val.Length + 1];
                padded[0] = 0x00;
                Array.Copy(val, 0, padded, 1, val.Length);
                return DerWrap(0x02, padded);
            }
            return DerWrap(0x02, val);
        }

        private void RunLoop()
        {
            try
            {
                while (!_stop)
                {
                    if (!_listener.Pending()) { Thread.Sleep(20); continue; }
                    using (TcpClient client = _listener.AcceptTcpClient())
                    {
                        try { HandleClient(client); }
                        catch (IOException) { }
                        catch (SocketException) { }
                    }
                }
            }
            catch (Exception ex) { LastError = ex.ToString(); }
        }

        private void HandleClient(TcpClient client)
        {
            NetworkStream ns = client.GetStream();
            byte seq = 0;
            byte[] nonce = Encoding.ASCII.GetBytes("12345678901234567890");

            // Send Initial Handshake v10 (Aurora MySQL 8.4.7)
            using (MemoryStream ms = new MemoryStream())
            {
                ms.WriteByte(0x0A);
                byte[] ver = Encoding.ASCII.GetBytes("8.4.7-aurora-mock\0");
                ms.Write(ver, 0, ver.Length);
                ms.Write(new byte[] { 1, 0, 0, 0 }, 0, 4); // conn id
                ms.Write(nonce, 0, 8);
                ms.WriteByte(0x00);
                // lower caps: LONG_PASSWORD | LONG_FLAG | CONNECT_WITH_DB | PROTOCOL_41 | TRANSACTIONS | SECURE_CONNECTION
                ushort lowCaps = 0xA20D;
                ms.WriteByte((byte)(lowCaps & 0xFF)); ms.WriteByte((byte)(lowCaps >> 8));
                ms.WriteByte(255); // charset
                ms.Write(new byte[] { 2, 0 }, 0, 2); // status
                // upper caps: PLUGIN_AUTH (0x0008) | MULTI_RESULTS (0x0002)
                ushort hiCaps = 0x000A;
                ms.WriteByte((byte)(hiCaps & 0xFF)); ms.WriteByte((byte)(hiCaps >> 8));
                ms.WriteByte(21); // auth plugin data len
                ms.Write(new byte[10], 0, 10);
                ms.Write(nonce, 8, 12);
                ms.WriteByte(0x00);
                byte[] plug = Encoding.ASCII.GetBytes("caching_sha2_password\0");
                ms.Write(plug, 0, plug.Length);
                WritePkt(ns, ms.ToArray(), ref seq);
            }

            // Read HandshakeResponse41
            byte[] resp = ReadPkt(ns, ref seq);
            if (_authMode == "fast")
            {
                WritePkt(ns, new byte[] { 0x01, 0x03 }, ref seq); // fast_auth_success
                WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq); // OK
                AuthSucceeded = true;
            }
            else if (_authMode == "rsa")
            {
                WritePkt(ns, new byte[] { 0x01, 0x04 }, ref seq); // perform_full_authentication
                byte[] reqKey = ReadPkt(ns, ref seq);
                if (reqKey.Length != 1 || reqKey[0] != 0x02) throw new Exception("Expected 0x02 public key request");
                byte[] pemBytes = Encoding.ASCII.GetBytes(_rsaPem);
                byte[] keyPkt = new byte[1 + pemBytes.Length];
                keyPkt[0] = 0x01;
                Array.Copy(pemBytes, 0, keyPkt, 1, pemBytes.Length);
                WritePkt(ns, keyPkt, ref seq);

                byte[] encPw = ReadPkt(ns, ref seq);
                byte[] dec = _rsa.Decrypt(encPw, true);
                for (int i = 0; i < dec.Length; i++) dec[i] = (byte)(dec[i] ^ nonce[i % nonce.Length]);
                string gotPw = Encoding.UTF8.GetString(dec).TrimEnd('\0');
                if (gotPw != _expectedPassword)
                {
                    WriteErr(ns, 1045, "Access denied: RSA password mismatch", ref seq);
                    return;
                }
                WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);
                AuthSucceeded = true;
            }
            else if (_authMode == "native")
            {
                byte[] newNonce = Encoding.ASCII.GetBytes("abcdefghij0123456789");
                using (MemoryStream ms = new MemoryStream())
                {
                    ms.WriteByte(0xFE);
                    byte[] p = Encoding.ASCII.GetBytes("mysql_native_password\0");
                    ms.Write(p, 0, p.Length);
                    ms.Write(newNonce, 0, newNonce.Length);
                    ms.WriteByte(0x00);
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
                byte[] swResp = ReadPkt(ns, ref seq);
                using (SHA1 sha1 = SHA1.Create())
                {
                    byte[] s1 = sha1.ComputeHash(Encoding.UTF8.GetBytes(_expectedPassword));
                    byte[] s2 = sha1.ComputeHash(s1);
                    byte[] comb = Concat(newNonce, s2);
                    byte[] s3 = sha1.ComputeHash(comb);
                    byte[] exp = new byte[20];
                    for (int i = 0; i < 20; i++) exp[i] = (byte)(s1[i] ^ s3[i]);
                    bool ok = (swResp.Length == 20);
                    for (int i = 0; ok && i < 20; i++) if (swResp[i] != exp[i]) ok = false;
                    if (!ok) { WriteErr(ns, 1045, "Native scramble mismatch", ref seq); return; }
                }
                WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);
                AuthSucceeded = true;
            }

            // Command loop
            while (!_stop)
            {
                byte[] cmd;
                try { cmd = ReadPkt(ns, ref seq); }
                catch { break; }
                if (cmd.Length == 0 || cmd[0] == 0x01) break; // COM_QUIT
                if (cmd[0] == 0x03)
                {
                    QueriesServed++;
                    string sql = Encoding.UTF8.GetString(cmd, 1, cmd.Length - 1).Trim();
                    lock (_sqlSync) { _executedSqls.Add(sql); }
                    if (sql.StartsWith("SET ", StringComparison.OrdinalIgnoreCase))
                    {
                        WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);
                    }
                    else if (sql.IndexOf("SHOW FULL TABLES", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        SendResultSet(ns, new string[] { "Tables_in_mockdb", "Table_type" }, new string[][] {
                            new string[] { "mock_users", "BASE TABLE" },
                            new string[] { "mock_orders", "BASE TABLE" }
                        }, ref seq, false);
                    }
                    else if (sql.StartsWith("SHOW GLOBAL VARIABLES", StringComparison.OrdinalIgnoreCase))
                    {
                        string[][] variables = LimitMetadata ? new string[0][] : new string[][] {
                            new string[] { "innodb_stats_persistent", "OFF" }, new string[] { "innodb_stats_auto_recalc", "ON" },
                            new string[] { "innodb_stats_persistent_sample_pages", "37" }, new string[] { "innodb_stats_transient_sample_pages", "11" }
                        };
                        SendResultSet(ns, new string[] { "Variable_name", "Value" }, variables, ref seq, false);
                    }
                    else if (sql.IndexOf("FROM information_schema.TABLES", StringComparison.OrdinalIgnoreCase) >= 0 &&
                             sql.IndexOf("CREATE_OPTIONS", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        SendResultSet(ns, new string[] { "TABLE_NAME", "ENGINE", "CREATE_OPTIONS" }, new string[][] {
                            new string[] { "mock_users", "InnoDB", "stats_persistent=1 STATS_AUTO_RECALC=0 stats_sample_pages=27" },
                            new string[] { "mock_orders", "InnoDB", "" }
                        }, ref seq, false);
                    }
                    else if (sql.IndexOf("FROM information_schema.STATISTICS", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        if (LimitMetadata)
                            WritePkt(ns, new byte[] { 0xFF, 0x76, 0x04, 35, 52, 50, 48, 48, 48 }, ref seq); // 1142 / 42000
                        else
                            SendResultSet(ns, new string[] { "TABLE_NAME", "INDEX_NAME", "NON_UNIQUE", "SEQ_IN_INDEX", "COLUMN_NAME",
                                "CARDINALITY", "INDEX_TYPE", "EXPRESSION", "SUB_PART", "COLLATION", "IS_VISIBLE" }, new string[][] {
                                new string[] { "mock_users", "idx_name_plan", "1", "1", "name", "2", "BTREE", null, "8", "A", "YES" },
                                new string[] { "mock_users", "idx_name_plan", "1", "2", "plan", "3", "BTREE", null, null, "D", "YES" },
                                new string[] { "mock_users", "PRIMARY", "0", "1", "id", "3", "BTREE", null, null, "A", "YES" },
                                new string[] { "mock_users", "ux_plan", "0", "1", null, "2", "BTREE", "lower(`plan`)", null, "A", "NO" }
                            }, ref seq, false);
                    }
                    else if (sql.IndexOf("information_schema.tables", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        SendResultSet(ns, new string[] { "TABLE_NAME", "TABLE_ROWS" }, new string[][] {
                            new string[] { "mock_users", RowEstimate },
                            new string[] { "mock_orders", RowEstimate }
                        }, ref seq, false);
                    }
                    else if (sql.IndexOf("mock_users", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        SendResultSet(ns, new string[] { "id", "name", "plan", "memo" }, new string[][] {
                            new string[] { "1", "山田, 太郎", "PRO", null },
                            new string[] { "2", "佐藤 \"花子\"", "FREE", "line1\nline2" },
                            new string[] { "3", "鈴木 一郎", "PRO", "" }
                        }, ref seq, true);
                    }
                    else
                    {
                        SendResultSet(ns, new string[] { "order_id", "user_id", "amount", "status", "created_at" }, new string[][] {
                            new string[] { "101", "1", "12000", "PAID", "2026-10-01 10:15:00" },
                            new string[] { "102", "1", "3400", "PAID", "2026-10-02 14:30:00" },
                            new string[] { "103", "2", "500", "CANCELLED", "2026-10-03 14:45:00" }
                        }, ref seq, true);
                    }
                }
            }
        }

        private void SendResultSet(NetworkStream ns, string[] cols, string[][] rows, ref byte seq, bool applyDelay)
        {
            WritePkt(ns, new byte[] { (byte)cols.Length }, ref seq);
            foreach (string col in cols)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    WriteLenStr(ms, "def"); WriteLenStr(ms, "mockdb"); WriteLenStr(ms, "t"); WriteLenStr(ms, "t");
                    WriteLenStr(ms, col); WriteLenStr(ms, col);
                    ms.WriteByte(0x0C);
                    ms.Write(new byte[] { 0xFF, 0x00, 0xFF, 0x00, 0x00, 0x00, 0xFD, 0x00, 0x00, 0x00, 0x00, 0x00 }, 0, 12);
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
            }
            WritePkt(ns, new byte[] { 0xFE, 0x00, 0x00, 0x02, 0x00 }, ref seq);
            int count = rows.Length * (applyDelay ? DataRepeats : 1);
            for (int i = 0; i < count; i++)
            {
                string[] r = rows[i % rows.Length];
                if (applyDelay && RowDelayMs > 0) Thread.Sleep(RowDelayMs);
                using (MemoryStream ms = new MemoryStream())
                {
                    foreach (string cell in r)
                    {
                        if (cell == null && applyDelay && BinaryMemo) ms.Write(new byte[] { 2, 0xFF, 0x2C }, 0, 3);
                        else if (cell == null) ms.WriteByte(0xFB);
                        else WriteLenStr(ms, cell);
                    }
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
            }
            WritePkt(ns, new byte[] { 0xFE, 0x00, 0x00, 0x02, 0x00 }, ref seq);
        }

        private static void WriteLenStr(Stream s, string v)
        {
            byte[] b = Encoding.UTF8.GetBytes(v);
            s.WriteByte((byte)b.Length);
            s.Write(b, 0, b.Length);
        }

        private static void WriteErr(NetworkStream ns, int code, string msg, ref byte seq)
        {
            byte[] mb = Encoding.UTF8.GetBytes("#28000" + msg);
            byte[] pkt = new byte[3 + mb.Length];
            pkt[0] = 0xFF; pkt[1] = (byte)(code & 0xFF); pkt[2] = (byte)(code >> 8);
            Array.Copy(mb, 0, pkt, 3, mb.Length);
            WritePkt(ns, pkt, ref seq);
        }

        private static byte[] ReadPkt(NetworkStream ns, ref byte seq)
        {
            byte[] hdr = new byte[4];
            ReadFull(ns, hdr, 4);
            int len = hdr[0] | (hdr[1] << 8) | (hdr[2] << 16);
            seq = (byte)(hdr[3] + 1);
            byte[] body = new byte[len];
            if (len > 0) ReadFull(ns, body, len);
            return body;
        }
        private static void ReadFull(NetworkStream ns, byte[] buf, int count)
        {
            int off = 0;
            while (off < count) { int r = ns.Read(buf, off, count - off); if (r <= 0) throw new EndOfStreamException(); off += r; }
        }
        private static void WritePkt(NetworkStream ns, byte[] body, ref byte seq)
        {
            byte[] hdr = new byte[] { (byte)(body.Length & 0xFF), (byte)((body.Length >> 8) & 0xFF), (byte)((body.Length >> 16) & 0xFF), seq++ };
            ns.Write(hdr, 0, 4);
            ns.Write(body, 0, body.Length);
            ns.Flush();
        }
        public void Dispose()
        {
            _stop = true;
            try { _listener.Stop(); } catch { }
            try { _rsa.Dispose(); } catch { }
        }
    }
}
'@
    if (-not ([System.Management.Automation.PSTypeName]'AuroraTestMock.MockMySql84Server').Type) {
        Add-Type -TypeDefinition $mockServerCs -ReferencedAssemblies @('System', 'System.Core')
    }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    foreach ($authMode in @('fast', 'rsa', 'native')) {
        $mock = New-Object AuroraTestMock.MockMySql84Server($authMode, 'SuperSecret84!')
        try {
            $mock.BinaryMemo = $authMode -eq 'fast'
            $expDir = Join-Path $workDir "mock_export_$authMode"
            $cfg = @{
                ServerName = '127.0.0.1'; Port = $mock.Port; Database = 'mockdb'; UserName = 'tester'; Password = 'SuperSecret84!'
                UseSshTunnel = $false; SshHost = ''; SshPort = 22; SshUser = ''; SshKeyPath = ''; SshPassphrase = ''
                SslMode = 'Disabled'; SslCaCert = ''
            }
            $exFiles = @(Invoke-AuroraBulkCsvExport -ConnConfig $cfg -ExportFolder $expDir)
            Assert-True ($mock.AuthSucceeded -and $exFiles.Count -eq 2) "MySQL 8.4.7 protocol ($authMode auth) connected and bulk-exported 2 tables cleanly"

            $exportQueries = $mock.GetExecutedSqls()
            Assert-True (@($exportQueries -match 'CREATE_OPTIONS|information_schema\.STATISTICS|SHOW GLOBAL VARIABLES').Count -eq 0) "CSV-only export does not fetch report metadata"
            $mock.ClearExecutedSqls()

            # Direct DB streaming analysis without exporting any CSV files
            $directAn = Invoke-AuroraDirectAnalysis -ConnConfig $cfg -DbLabel "Direct_$authMode"
            Assert-ReadOnlyQueries $mock.GetExecutedSqls() 'DirectAnalyze'
            $csvAn = [AuroraAnalyzer.CsvAnalysisEngine]::AnalyzeFolder($expDir)
            $directUsers = $directAn.Tables | Where-Object { $_.TableName -eq 'mock_users' }
            $csvUsers = $csvAn.Tables | Where-Object { $_.TableName -eq 'mock_users' }
            Assert-True ($directAn.IsDirectDb -and $directAn.SourceMode -eq 'DirectDB' -and $directAn.TableCount -eq $csvAn.TableCount -and $directAn.TotalRows -eq $csvAn.TotalRows -and $directAn.TotalColumns -eq $csvAn.TotalColumns) "Direct DB analysis ($authMode auth) matches CSV analysis table/row/column counts exactly"
            Assert-True ($directAn.TotalFileBytes -eq $csvAn.TotalFileBytes -and $directAn.TotalEstInnoDbBytes -eq $csvAn.TotalEstInnoDbBytes -and $directUsers.FileSizeBytes -eq $csvUsers.FileSizeBytes -and $directUsers.EncodingName -eq 'UTF-8 (DB直接)' -and $directUsers.FileName -eq 'mockdb.mock_users') "Direct DB analysis ($authMode auth) matches CSV-equivalent byte size ($($directAn.TotalFileBytes)B) and InnoDB size with zero CSV files"

            if ($authMode -eq 'rsa') {
                $usersCsv = Get-Content -LiteralPath (Join-Path $expDir 'mock_users.csv') -Raw -Encoding UTF8
                Assert-True ($usersCsv -match '"山田, 太郎"' -and $usersCsv -match '"佐藤 ""花子"""') "Exported CSV properly RFC-4180 quotes Japanese commas & quotes"
            }
            if ($authMode -eq 'rsa' -and -not $PortableOnly) {
                # Full two-stage .bat -> .ps1 ExportAndAnalyze by A5M2 Registered DB Name!
                $mockRegConn = "__ConnectionType=Internal;ProviderName=MySQL;ServerName=127.0.0.1;Port=$($mock.Port);Database=mockdb;UserName=tester;UseSSL=False"
                New-ItemProperty -Path $dsKey -Name 'Mock_Aurora_84' -Value $mockRegConn -PropertyType String -Force | Out-Null
                $fullExpDir = Join-Path $workDir 'full_bat_export'
                $fullOutXlsx = Join-Path $workDir 'full_bat_report.xlsx'
                $fullOut = cmd.exe /c "`"$batPath`" -Mode ExportAndAnalyze -NoGui -A5DbName `"Mock_Aurora_84`" -A5RegistryRoot `"$testRegRoot`" -DbPassword `"SuperSecret84!`" -InputFolder `"$fullExpDir`" -OutputPath `"$fullOutXlsx`" -ExcelEngine OpenXml" 2>&1
                Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath (Join-Path $fullExpDir 'mock_users.csv')) -and (Test-Path -LiteralPath $fullOutXlsx)) "Full .bat ExportAndAnalyze via A5M2 registered DB name succeeded end-to-end"
                if ($LASTEXITCODE -ne 0) { Write-Host ($fullOut -join "`n") -ForegroundColor Red }

                # Full two-stage .bat -> .ps1 DirectAnalyze (NO -InputFolder, NO CSV files exported!)
                $directOutDir = Join-Path $workDir 'direct_bat_out'
                New-Item -ItemType Directory -Path $directOutDir -Force | Out-Null
                $directOutXlsx = Join-Path $directOutDir 'direct_bat_report.xlsx'
                $directOut = cmd.exe /c "`"$batPath`" -Mode DirectAnalyze -NoGui -A5DbName `"Mock_Aurora_84`" -A5RegistryRoot `"$testRegRoot`" -DbPassword `"SuperSecret84!`" -OutputPath `"$directOutXlsx`" -ExcelEngine OpenXml" 2>&1
                $directCsvCount = @(Get-ChildItem -LiteralPath $directOutDir -Filter '*.csv' -Recurse).Count
                Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $directOutXlsx) -and $directCsvCount -eq 0) "Full .bat DirectAnalyze via A5M2 registered DB name succeeded with 0 CSV files created"
                if ($LASTEXITCODE -ne 0) { Write-Host ($directOut -join "`n") -ForegroundColor Red }

                # Verify DirectAnalyze workbook OOXML metadata & cross-mode parity with ExportAndAnalyze
                $dz = [System.IO.Compression.ZipFile]::OpenRead($directOutXlsx)
                try {
                    $ds1Sr = New-Object System.IO.StreamReader($dz.GetEntry('xl/worksheets/sheet1.xml').Open()); $ds1Text = $ds1Sr.ReadToEnd(); $ds1Sr.Dispose()
                    $ds2Sr = New-Object System.IO.StreamReader($dz.GetEntry('xl/worksheets/sheet2.xml').Open()); $ds2Text = $ds2Sr.ReadToEnd(); $ds2Sr.Dispose()
                    Assert-True ($ds1Text -match 'DB直接分析' -and $ds1Text -match 'Mock_Aurora_84' -and $ds2Text -match 'mockdb\.mock_users' -and $ds2Text -match 'UTF-8 \(DB直接\)') "DirectAnalyze workbook records DirectDB metadata and A5M2 registered DB label"
                }
                finally { $dz.Dispose() }

                $crossModeCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($fullOutXlsx, $directOutXlsx)
                Assert-True ($crossModeCmp.TotalUniqueTableCount -eq 2 -and $crossModeCmp.UnchangedTableCount -eq 2 -and $crossModeCmp.UpdatedSheetCount -eq 0 -and $crossModeCmp.AddedSheetCount -eq 0 -and $crossModeCmp.DeletedTableCount -eq 0) "CompareAnalysisWorkbooks(CSV ExportAndAnalyze vs DirectAnalyze) yields 0 false positives (2/2 unchanged)"
            }
            if ($authMode -eq 'native') {
                $mockList = Join-Path $workDir 'mock portable.a5dblist'
                [IO.File]::WriteAllLines($mockList, @('[DatabaseList]', "検証DB=ProviderName=MySQL;ServerName=127.0.0.1;Port=$($mock.Port);Database=mockdb;UserName=tester;UseSSL=False"), [Text.Encoding]::UTF8)
                $portableCsv = Join-Path $workDir 'portable_csv'
                $portableReport = Join-Path $workDir 'portable.xlsx'
                $mock.ClearExecutedSqls()
                $portableOut = & $batPath -Mode ExportAndAnalyze -NoGui -A5DbListPath $mockList -A5DbName '検証DB' -DbPassword $cfg.Password -InputFolder $portableCsv -OutputPath $portableReport -ExcelEngine OpenXml
                Assert-True ($LASTEXITCODE -eq 0 -and @(Get-ChildItem -LiteralPath $portableCsv -Filter '*.csv').Count -eq 2 -and (Test-Path -LiteralPath $portableReport)) "Portable .bat export authenticates and creates two CSVs and an Excel report"
                if ($LASTEXITCODE -ne 0) { Write-Host ($portableOut -join "`n") -ForegroundColor Red }

                Assert-ReadOnlyQueries $mock.GetExecutedSqls() 'ExportAndAnalyze'
                $portableDirectDir = Join-Path $workDir 'portable_direct_out'
                New-Item -ItemType Directory -Path $portableDirectDir -Force | Out-Null
                $portableDirectReport = Join-Path $portableDirectDir 'portable_direct.xlsx'
                $portableDirectOut = & $batPath -Mode DirectAnalyze -NoGui -A5DbListPath $mockList -A5DbName '検証DB' -DbPassword $cfg.Password -OutputPath $portableDirectReport -ExcelEngine OpenXml
                $portableDirectCsvs = @(Get-ChildItem -LiteralPath $portableDirectDir -Filter '*.csv' -Recurse).Count
                Assert-True ($LASTEXITCODE -eq 0 -and $portableDirectCsvs -eq 0 -and (Test-Path -LiteralPath $portableDirectReport)) "Portable .bat DirectAnalyze creates Excel report without InputFolder or CSV export"
                if ($LASTEXITCODE -ne 0) { Write-Host ($portableDirectOut -join "`n") -ForegroundColor Red }
                foreach ($path in $portableReport, $portableDirectReport) {
                    $rows = @(Get-IndexSheetRows $path)
                    $pk = $rows | Where-Object { $_.C -ceq 'PRIMARY' }
                    $idx = $rows | Where-Object { $_.C -ceq 'idx_name_plan' }
                    $ux = $rows | Where-Object { $_.C -ceq 'ux_plan' }
                    $none = $rows | Where-Object { $_.A -ceq 'mock_orders' }
                    Assert-True ($rows.Count -eq 4 -and $pk.B -eq 'PRIMARY KEY' -and $idx.B -eq 'INDEX' -and $idx.D -ceq '`name`(8), `plan` DESC' -and $idx.F -eq '可視' -and $ux.B -eq 'UNIQUE' -and $ux.D -ceq '(lower(`plan`))' -and $ux.F -eq '不可視') "Default workbook shows ordered composite, primary and invisible functional indexes ($path)"
                    Assert-True ($pk.H -eq 'ON（テーブル指定）' -and $pk.I -eq 'OFF（テーブル指定）' -and $pk.J -eq '27（テーブル指定）' -and $none.B -eq 'なし' -and $none.H -eq 'OFF（サーバー既定）' -and $none.I -eq 'ON（サーバー既定）' -and $none.J -eq '37（サーバー既定）' -and $none.K -eq '11（サーバー既定）') "Workbook distinguishes table overrides, inherited settings and confirmed absence of indexes ($path)"
                }
                $offlinePath = Join-Path $workDir 'offline_detailed.xlsx'
                $mock.ClearExecutedSqls()
                $null = Invoke-AnalyzerPipeline -RunMode AnalyzeOnly -CsvFolder $portableCsv -ExcelOutputPath $offlinePath -Engine OpenXml -DetailedAnalysis
                $offlineRows = @(Get-IndexSheetRows $offlinePath)
                Assert-True ($mock.GetExecutedSqls().Length -eq 0 -and $offlineRows.Count -eq 2 -and @($offlineRows | Where-Object { $_.B -ne '未取得（DB未接続）' -or $_.H -ne '未取得' }).Count -eq 0) 'CSV-only detailed report includes every table with offline metadata status'

                $mock.LimitMetadata = $true
                $limitedPath = Join-Path $workDir 'limited.xlsx'
                $null = Invoke-AnalyzerPipeline -RunMode DirectAnalyze -ConnConfig $cfg -ExcTables 'mock_users' -ExcelOutputPath $limitedPath -Engine OpenXml
                $limited = @(Get-IndexSheetRows $limitedPath)
                Assert-True ($limited.Count -eq 1 -and $limited[0].A -eq 'mock_orders' -and $limited[0].B -eq '未取得' -and $limited[0].H -eq 'サーバー既定（値未取得）') 'Denied index query and unavailable defaults remain unknown for the selected table'
                $crossMode = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($portableDirectReport,$portableReport)
                Assert-True ($crossMode.TotalUniqueTableCount -eq 2 -and $crossMode.UnchangedTableCount -eq 2) "Direct and CSV-backed Excel reports have identical table and column statistics"
            }
        }
        finally { $mock.Dispose() }
    }

    Write-Host "`n=== 4B. Interruption (Cancel), Atomic .csv.part Cleanup & CSV Resume Tests ===" -ForegroundColor Cyan
    $mockResume = New-Object AuroraTestMock.MockMySql84Server('rsa', 'SuperSecret84!')
    try {
        $resumeCfg = @{
            ServerName = '127.0.0.1'; Port = $mockResume.Port; Database = 'mockdb'; UserName = 'tester'; Password = 'SuperSecret84!'
            UseSshTunnel = $false; SshHost = ''; SshPort = 22; SshUser = ''; SshKeyPath = ''; SshPassphrase = ''
            SslMode = 'Disabled'; SslCaCert = ''
        }

        # Baseline fresh export+analyze for parity verification
        $freshDir = Join-Path $workDir 'resume_fresh_csv'
        $freshXlsx = Join-Path $workDir 'resume_fresh.xlsx'
        $null = Invoke-AnalyzerPipeline -RunMode 'ExportAndAnalyze' -ConnConfig $resumeCfg -CsvFolder $freshDir -ExcelOutputPath $freshXlsx -Engine 'OpenXml'

        # Case A: Cancel mid-stream during 2nd table (mock_orders) after 1st table (mock_users) completes
        $resumeDir = Join-Path $workDir 'resume_interrupted_csv'
        $resumeXlsx = Join-Path $workDir 'resume_continued.xlsx'
        $mockResume.RowDelayMs = 80
        $mockResume.ClearExecutedSqls()
        $cancelState = New-Object AuroraAnalyzer.OperationCancelState
        $stateBox = @{ SawSecondTable = $false }
        $logCancel = {
            param($m, $p)
            if ($m -like '*エクスポート中: mock_orders*') { $stateBox.SawSecondTable = $true }
        }.GetNewClosure()
        $pumpCancel = {
            if ($stateBox.SawSecondTable -and (Test-Path -LiteralPath (Join-Path $resumeDir 'mock_orders.csv.part'))) {
                $cancelState.Cancel()
            }
        }.GetNewClosure()

        $caughtCancel = $false
        try {
            $null = Invoke-AnalyzerPipeline -RunMode 'ExportAndAnalyze' -ConnConfig $resumeCfg -CsvFolder $resumeDir -ExcelOutputPath $resumeXlsx -Engine 'OpenXml' -LogCallback $logCancel -CancelState $cancelState -PumpCallback $pumpCancel
        }
        catch {
            $caughtCancel = ($cancelState.IsCancelled) -or ($_.Exception -is [System.OperationCanceledException]) -or ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException -is [System.OperationCanceledException])
        }
        Assert-True $caughtCancel "Mid-stream CSV export cancellation raises OperationCanceledException cleanly"
        $leftoverParts = @(Get-ChildItem -LiteralPath $resumeDir -Filter '*.csv.part' -ErrorAction SilentlyContinue)
        Assert-True ((Test-Path -LiteralPath (Join-Path $resumeDir 'mock_users.csv')) -and -not (Test-Path -LiteralPath (Join-Path $resumeDir 'mock_orders.csv')) -and $leftoverParts.Count -eq 0 -and -not (Test-Path -LiteralPath $resumeXlsx)) "Interrupted export preserves completed CSV, deletes incomplete .csv.part, and leaves no partial Excel"

        $progInterrupted = Read-ExportProgress -ExportFolder $resumeDir
        $sumInterrupted = Get-ExportFolderResumeSummary -ExportFolder $resumeDir
        Assert-True ($null -ne $progInterrupted -and $progInterrupted.Status -eq 'Interrupted' -and $progInterrupted.TotalTables -eq 2 -and $progInterrupted.CompletedTables.ContainsKey('mock_users') -and -not $progInterrupted.CompletedTables.ContainsKey('mock_orders')) "Export progress checkpoint records Interrupted status with mock_users completed"
        Assert-True ($null -ne $sumInterrupted -and $sumInterrupted.HasProgressFile -and $sumInterrupted.ProgressStatus -eq 'Interrupted' -and $sumInterrupted.RecordedDone -eq 1 -and $sumInterrupted.ExistingCsvCount -eq 1 -and $sumInterrupted.IncompletePartCount -eq 0) "Get-ExportFolderResumeSummary accurately detects resumable folder state"

        # Resume from interrupted folder via ExportAndAnalyze -Resume
        $mockResume.RowDelayMs = 0
        $mockResume.ClearExecutedSqls()
        [IO.File]::WriteAllText((Join-Path $resumeDir 'mock_orders.csv'), "old`r`nstale`r`n")
        [IO.File]::WriteAllText((Join-Path $resumeDir 'unrelated.csv'), "id`r`n9`r`n")
        $resumeLog = [Collections.Generic.List[string]]::new()
        $resumedRes = Invoke-AnalyzerPipeline -RunMode 'ExportAndAnalyze' -ConnConfig $resumeCfg -CsvFolder $resumeDir -ExcelOutputPath $resumeXlsx -Engine 'OpenXml' -Resume -LogCallback { param($message) $resumeLog.Add($message) }
        Assert-True (($resumeLog -match 'CSV解析中.*mock_users.csv').Count -eq 1 -and ($resumeLog -match '出力時の集計を使用.*mock_orders.csv').Count -eq 1) "Resume reads only skipped CSVs and uses the streamed profile for newly exported tables"
        $resumedIndexes = @(Get-IndexSheetRows $resumeXlsx)
        Assert-True ($resumedIndexes.Count -eq 4 -and @($resumedIndexes | Where-Object { $_.A -eq 'mock_users' -and $_.C -eq 'PRIMARY' }).Count -eq 1) "Resumed workbook includes current DB metadata for the skipped CSV and excludes unrelated files"
        $usersExpEntry = $resumedRes.ExportedTables | Where-Object { $_.TableName -eq 'mock_users' }
        $ordersExpEntry = $resumedRes.ExportedTables | Where-Object { $_.TableName -eq 'mock_orders' }
        Assert-True ($resumedRes.ExportedTables.Count -eq 2 -and $usersExpEntry.Skipped -and -not $ordersExpEntry.Skipped) "Resume skips already-exported mock_users and exports only remaining mock_orders"
        Assert-True ($mockResume.CountTableSelects('mock_users') -eq 0 -and $mockResume.CountTableSelects('mock_orders') -eq 1) "Resume issues 0 SELECT queries for skipped table and 1 SELECT for remaining table"
        $progCompleted = Read-ExportProgress -ExportFolder $resumeDir
        Assert-True ($null -ne $progCompleted -and $progCompleted.Status -eq 'Completed' -and $progCompleted.CompletedTables.Count -eq 2) "Progress checkpoint updates to Completed with all 2 tables after resume"
        $resumeParity = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($freshXlsx, $resumeXlsx)
        Assert-True ((Test-Path -LiteralPath $resumeXlsx) -and $resumeParity.TotalUniqueTableCount -eq 2 -and $resumeParity.UnchangedTableCount -eq 2 -and $resumeParity.UpdatedSheetCount -eq 0 -and $resumeParity.AddedSheetCount -eq 0) "Resumed ExportAndAnalyze produces analysis Excel identical to fresh run (2/2 unchanged)"

        $mockResume.RowDelayMs = 80
        $mockResume.DataRepeats = 4
        $progressLog = New-Object 'System.Collections.Generic.List[string]'
        $percentTrace = [Collections.Generic.List[int]]::new()
        $recordProgress = {
            param($message, $pct, $csvPct = -1)
            $progressLog.Add($message)
            if ($csvPct -ge 0) { $percentTrace.Add($csvPct) }
        }
        $singleDir = Join-Path $workDir 'single_table'
        $single = Invoke-AnalyzerPipeline -RunMode ExportOnly -ConnConfig $resumeCfg -CsvFolder $singleDir -IncTables mock_users -LogCallback $recordProgress
        $progressText = $progressLog -join "`n"
        Assert-True ($progressText -match 'CSV出力\s+[1-9]\d?%.*件' -and $progressText -match 'CSV出力\s+100%') "A single slow table reports intermediate CSV percentages and reaches 100% after publication"
        Assert-True (($percentTrace -join ',') -ceq (($percentTrace | Sort-Object) -join ',') -and $percentTrace[0] -eq 0 -and @($percentTrace -eq 100).Count -eq 1 -and $percentTrace[-1] -eq 100) "An underestimated table advances monotonically and reports completion exactly once"
        Assert-True ($single.ExportedTables.Count -eq 1 -and $single.ExportedTables[0].RowCount -eq 12) "Single-table export returns a table collection and all rows despite a low estimate"
        $mockResume.RowDelayMs = 0
        $mockResume.DataRepeats = 1

        $beforeCheckpoint = [IO.File]::ReadAllText((Join-Path $resumeDir '_export_progress.json'))
        $mismatch = ''
        try { $null = Invoke-AuroraBulkCsvExport -ConnConfig $resumeCfg -ExportFolder $resumeDir -Resume -MaxRowsPerTable 1 }
        catch { $mismatch = $_.Exception.Message }
        Assert-True ($mismatch -match '上限' -and [IO.File]::ReadAllText((Join-Path $resumeDir '_export_progress.json')) -ceq $beforeCheckpoint) "Incompatible resume preserves the checkpoint and files"

        $oldFile = Join-Path $singleDir 'mock_users.csv'
        $oldHash = (Get-ContentSha256 -LiteralPath $oldFile)
        $stopOverwrite = [AuroraAnalyzer.OperationCancelState]::new()
        $stopAtPart = { if ([IO.File]::Exists($oldFile + '.part')) { $stopOverwrite.Cancel() } }.GetNewClosure()
        $mockResume.RowDelayMs = 120
        $stopped = $false
        try { $null = Invoke-AuroraBulkCsvExport -ConnConfig $resumeCfg -ExportFolder $singleDir -IncludeTables mock_users -CancelState $stopOverwrite -PumpCallback $stopAtPart }
        catch { $stopped = $stopOverwrite.IsCancelled }
        Assert-True ($stopped -and (Get-ContentSha256 -LiteralPath $oldFile) -ceq $oldHash -and -not [IO.File]::Exists($oldFile + '.part') -and (Get-ExportFolderResumeSummary $singleDir).RecordedDone -eq 0) "Interrupted overwrite preserves the previous CSV without marking it complete for this run"

        $mockResume.RowEstimate = $null
        $mockResume.RowDelayMs = 120
        $progressLog.Clear()
        $unknown = Invoke-AnalyzerPipeline -RunMode ExportOnly -ConnConfig $resumeCfg -CsvFolder $singleDir -IncTables mock_users -MaxRows 2 -LogCallback $recordProgress
        Assert-True (($progressLog -join "`n") -match '総件数不明' -and $unknown.ExportedTables[0].RowCount -eq 2) "Unknown estimate shows live row count and respects the row limit"
        $mockResume.RowDelayMs = 0
        $mockResume.RowEstimate = '3'
        $mockResume.DataRepeats = 0
        $emptyDir = Join-Path $workDir 'empty_table'
        $empty = Invoke-AnalyzerPipeline -RunMode ExportOnly -ConnConfig $resumeCfg -CsvFolder $emptyDir -IncTables mock_users
        $emptyDirect = Invoke-AuroraDirectAnalysis -ConnConfig $resumeCfg -IncludeTables mock_users
        $emptySize = [IO.FileInfo]::new($empty.ExportedTables[0].CsvPath).Length
        Assert-True ($emptySize -gt 3 -and $emptyDirect.TotalRows -eq 0 -and $emptyDirect.TotalFileBytes -eq $emptySize -and $emptyDirect.TotalColumns -eq 4) "Header-only CSV and direct analysis agree for an empty table"
        $mockResume.DataRepeats = 1

        $version1 = $beforeCheckpoint | ConvertFrom-Json
        $version1.Version = 1
        $version1.PSObject.Properties.Remove('Port')
        $manifest = Join-Path $resumeDir '_export_progress.json'
        [IO.File]::WriteAllText($manifest, ($version1 | ConvertTo-Json -Depth 6))
        [IO.File]::AppendAllText((Join-Path $resumeDir 'mock_orders.csv'), 'truncated')
        $repair = @(Invoke-AuroraBulkCsvExport -ConnConfig $resumeCfg -ExportFolder $resumeDir -Resume)
        Assert-True ($repair[0].Skipped -and -not $repair[1].Skipped -and (Read-ExportProgress $resumeDir).Version -eq 2) "Version 1 checkpoints remain usable and size mismatches are fetched again"
        [IO.File]::WriteAllText($manifest, '{broken')
        $invalid = ''
        try { $null = Invoke-AuroraBulkCsvExport -ConnConfig $resumeCfg -ExportFolder $resumeDir -Resume }
        catch { $invalid = $_.Exception.Message }
        Assert-True ($invalid -match '進捗記録' -and [IO.File]::ReadAllText($manifest) -ceq '{broken') "Damaged checkpoint is preserved and cannot silently adopt existing files"

        $reportCancel = [AuroraAnalyzer.OperationCancelState]::new()
        $cancelAtSave = { param($message, $pct) if ($pct -eq 98) { $reportCancel.Cancel() } }.GetNewClosure()
        $originalHash = (Get-ContentSha256 -LiteralPath $freshXlsx)
        $cancelledSave = $false
        try {
            $null = Invoke-AnalyzerPipeline -RunMode DirectAnalyze -ConnConfig $resumeCfg -ExcelOutputPath $freshXlsx -Engine OpenXml -LogCallback $cancelAtSave -CancelState $reportCancel
        }
        catch { $cancelledSave = $reportCancel.IsCancelled }
        Assert-True ($cancelledSave -and (Get-ContentSha256 -LiteralPath $freshXlsx) -ceq $originalHash -and @(Get-ChildItem -LiteralPath $workDir -Filter '.aurora-*.xlsx').Count -eq 0) "Cancelling DirectAnalyze during workbook save preserves the previous workbook and cleans staging"

        $reportCancel = [AuroraAnalyzer.OperationCancelState]::new()
        $cancelAtSave = { param($message, $pct) if ($pct -eq 98) { $reportCancel.Cancel() } }.GetNewClosure()
        $cancelledSave = $false
        try {
            $null = Invoke-AnalyzerPipeline -RunMode ExportAndAnalyze -ConnConfig $resumeCfg -CsvFolder $freshDir -ExcelOutputPath $freshXlsx -Engine OpenXml -Resume -LogCallback $cancelAtSave -CancelState $reportCancel
        }
        catch { $cancelledSave = $reportCancel.IsCancelled }
        Assert-True ($cancelledSave -and (Read-ExportProgress $freshDir).Status -eq 'CsvCompleted' -and (Get-ContentSha256 -LiteralPath $freshXlsx) -ceq $originalHash) "An interrupted Excel phase leaves a resumable checkpoint with all CSVs complete"
        $mockResume.ClearExecutedSqls()
        $null = Invoke-AnalyzerPipeline -RunMode ExportAndAnalyze -ConnConfig $resumeCfg -CsvFolder $freshDir -ExcelOutputPath $freshXlsx -Engine OpenXml -Resume
        Assert-True ((Read-ExportProgress $freshDir).Status -eq 'Completed' -and $mockResume.CountTableSelects('mock_users') -eq 0 -and $mockResume.CountTableSelects('mock_orders') -eq 0) "Resuming after report interruption publishes Excel without fetching any table again"

        # Case B: Resume from legacy folder WITHOUT _export_progress.json + 0-byte CSV + stray .csv.part
        $legacyDir = Join-Path $workDir 'resume_legacy_csv'
        New-Item -ItemType Directory -Path $legacyDir -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $freshDir 'mock_users.csv') -Destination (Join-Path $legacyDir 'mock_users.csv')
        [System.IO.File]::WriteAllBytes((Join-Path $legacyDir 'mock_orders.csv'), [byte[]]@())
        [System.IO.File]::WriteAllText((Join-Path $legacyDir 'mock_orders.csv.part'), 'partial,data')
        $mockResume.ClearExecutedSqls()
        $legacyExp = @(Invoke-AuroraBulkCsvExport -ConnConfig $resumeCfg -ExportFolder $legacyDir -Resume)
        $legacyUsers = $legacyExp | Where-Object { $_.TableName -eq 'mock_users' }
        $legacyOrders = $legacyExp | Where-Object { $_.TableName -eq 'mock_orders' }
        $legacyPartsAfter = @(Get-ChildItem -LiteralPath $legacyDir -Filter '*.csv.part' -ErrorAction SilentlyContinue)
        Assert-True ($legacyUsers.Skipped -and -not $legacyOrders.Skipped -and $mockResume.CountTableSelects('mock_users') -eq 0 -and $mockResume.CountTableSelects('mock_orders') -eq 1 -and $legacyPartsAfter.Count -eq 0 -and (Get-Item (Join-Path $legacyDir 'mock_orders.csv')).Length -gt 0) "Resume without checkpoint skips valid existing CSV, cleans .part, and re-exports 0-byte/incomplete CSV"

        # Case C: CLI two-stage .bat -Mode ExportAndAnalyze -NoGui -Resume
        $batResumeList = Join-Path $workDir 'bat_resume.a5dblist'
        [IO.File]::WriteAllLines($batResumeList, @('[DatabaseList]', "続行検証DB=ProviderName=MySQL;ServerName=127.0.0.1;Port=$($mockResume.Port);Database=mockdb;UserName=tester;UseSSL=False"), [Text.Encoding]::UTF8)
        $batResumeDir = Join-Path $workDir 'bat_resume_csv'
        $batResumeXlsx = Join-Path $workDir 'bat_resume.xlsx'
        New-Item -ItemType Directory -Path $batResumeDir -Force | Out-Null
        Copy-Item -LiteralPath (Join-Path $freshDir 'mock_users.csv') -Destination (Join-Path $batResumeDir 'mock_users.csv')
        $mockResume.ClearExecutedSqls()
        $batResOut = & $batPath -Mode ExportAndAnalyze -NoGui -A5DbListPath $batResumeList -A5DbName '続行検証DB' -DbPassword $resumeCfg.Password -InputFolder $batResumeDir -OutputPath $batResumeXlsx -ExcelEngine OpenXml -Resume
        Assert-True ($LASTEXITCODE -eq 0 -and $mockResume.CountTableSelects('mock_users') -eq 0 -and $mockResume.CountTableSelects('mock_orders') -eq 1 -and (Test-Path -LiteralPath $batResumeXlsx)) "CLI .bat -Mode ExportAndAnalyze -NoGui -Resume skips existing CSV and completes analysis"
        if ($LASTEXITCODE -ne 0) { Write-Host ($batResOut -join "`n") -ForegroundColor Red }
        Assert-True (($batResOut -join "`n") -match 'CSV出力 100%') "CLI prints CSV percentage even with redirected output"

        $guiDir = Join-Path $workDir 'gui_interrupt'
        $guiReport = Join-Path $workDir 'gui_interrupt.xlsx'
        $guiNotice = @{ Caption = ''; Text = ''; Progress = ''; LockDenied = $false }
        $recordNotice = { param($owner,$text,$caption,$icon) $guiNotice.Caption = $caption; $guiNotice.Text = $text }.GetNewClosure()
        $guiParams = @{ InitialMode = 'ExportAndAnalyze'; InitialExcelEngine = 'OpenXml'; InitialA5DbListPath = $batResumeList; InitialA5DbName = '続行検証DB'
            InitialInputFolder = $guiDir; InitialOutputPath = $guiReport; ShowMessage = $recordNotice }
        $gui = New-AnalyzerGuiForm @guiParams
        $timer = [Windows.Forms.Timer]::new()
        try {
            $gui.ShowInTaskbar = $false
            $gui.Opacity = 0
            $gui.Show()
            $dbGroup = $gui.Controls | Where-Object Text -like '3. A5:*'
            $passBox = $dbGroup.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] -and $_.UseSystemPasswordChar } | Sort-Object Left | Select-Object -First 1
            $passBox.Text = $resumeCfg.Password
            ($gui.Controls | Where-Object Text -like '完了後にExcel*').Checked = $false
            $mockResume.RowDelayMs = 100
            $mockResume.DataRepeats = 3
            $cancelButton = $gui.Controls.Find('CancelButton',$true)[0]
            $progressLabel = $gui.Controls.Find('ProgressPercent',$true)[0]
            $timer.Interval = 25
            $timer.Add_Tick({
                if ($cancelButton.Enabled -and $progressLabel.Text -match 'CSV (?:[5-9]\d)%' -and [IO.File]::Exists((Join-Path $guiDir 'mock_orders.csv.part'))) {
                    $timer.Stop()
                    $guiNotice.Progress = $progressLabel.Text
                    try { $otherLock = Open-ExportFolderLock $guiDir; $otherLock.Dispose() }
                    catch { $guiNotice.LockDenied = $_.Exception.Message -match 'ロック' }
                    $cancelButton.PerformClick()
                }
            }.GetNewClosure())
            $timer.Start()
            ($gui.Controls | Where-Object Text -eq '実行開始').PerformClick()
            Assert-True ($guiNotice.Caption -eq '中断' -and $guiNotice.Progress -match 'CSV' -and $guiNotice.LockDenied -and (Get-ExportFolderResumeSummary $guiDir).RecordedDone -eq 1) "GUI cancel button interrupts a live transfer while the folder is locked"
        }
        finally { $timer.Dispose(); $gui.Dispose() }
        $mockResume.RowDelayMs = 0
        $mockResume.ClearExecutedSqls()
        $resumeForm = New-AnalyzerGuiForm @guiParams
        try {
            Assert-True ($resumeForm.Controls.Find('ResumeExport',$true)[0].Checked -and -not [IO.File]::Exists($guiReport) -and -not [IO.File]::Exists((Join-Path $guiDir 'mock_orders.csv.part'))) "Reopening the interrupted folder selects resume and leaves only completed data"
            $resumeForm.ShowInTaskbar = $false
            $resumeForm.Opacity = 0
            $resumeForm.Show()
            $dbGroup = $resumeForm.Controls | Where-Object Text -like '3. A5:*'
            $passBox = $dbGroup.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] -and $_.UseSystemPasswordChar } | Sort-Object Left | Select-Object -First 1
            $passBox.Text = $resumeCfg.Password
            ($resumeForm.Controls | Where-Object Text -like '完了後にExcel*').Checked = $false
            ($resumeForm.Controls | Where-Object Text -eq '実行開始').PerformClick()
            Assert-True ($guiNotice.Caption -eq '完了' -and [IO.File]::Exists($guiReport) -and $mockResume.CountTableSelects('mock_users') -eq 0 -and $mockResume.CountTableSelects('mock_orders') -eq 1) "GUI resumes the selected folder, fetches only the unfinished table and publishes Excel ($($guiNotice.Text))"
            $resumeForm.Controls.Find('DirectAnalyzeMode',$true)[0].Checked = $true
            $paths = $resumeForm.Controls | Where-Object Text -like '2. 入力フォルダ*'
            $boxes = @($paths.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] } | Sort-Object Top)
            $directDir = Join-Path $workDir 'gui_direct_only'
            $boxes[0].Text = ''
            $boxes[1].Text = Join-Path $directDir 'direct.xlsx'
            ($resumeForm.Controls | Where-Object Text -eq '実行開始').PerformClick()
            Assert-True ($guiNotice.Caption -eq '完了' -and [IO.File]::Exists($boxes[1].Text) -and @(Get-ChildItem -LiteralPath $directDir -File).Count -eq 1) "GUI DirectAnalyze publishes just the workbook with no input folder"
        }
        finally { $resumeForm.Dispose() }
        $mockResume.DataRepeats = 1

        # Case D: DirectAnalyze & AnalyzeOnly cancellation safety
        $cancelDirect = New-Object AuroraAnalyzer.OperationCancelState
        $cancelDirect.Cancel()
        $directCancelCaught = $false
        $cancelDirectXlsx = Join-Path $workDir 'cancelled_direct.xlsx'
        try {
            $null = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $resumeCfg -ExcelOutputPath $cancelDirectXlsx -Engine 'OpenXml' -CancelState $cancelDirect
        }
        catch {
            $directCancelCaught = ($_.Exception -is [System.OperationCanceledException]) -or ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException -is [System.OperationCanceledException])
        }
        Assert-True ($directCancelCaught -and -not (Test-Path -LiteralPath $cancelDirectXlsx)) "DirectAnalyze immediately honors OperationCancelState without creating output"

        $cancelAnalyze = New-Object AuroraAnalyzer.OperationCancelState
        $cancelAnalyze.Cancel()
        $analyzeCancelCaught = $false
        $cancelAnalyzeXlsx = Join-Path $workDir 'cancelled_analyze.xlsx'
        try {
            $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $freshDir -ExcelOutputPath $cancelAnalyzeXlsx -Engine 'OpenXml' -CancelState $cancelAnalyze
        }
        catch {
            $analyzeCancelCaught = ($_.Exception -is [System.OperationCanceledException]) -or ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException -is [System.OperationCanceledException])
        }
        Assert-True ($analyzeCancelCaught -and -not (Test-Path -LiteralPath $cancelAnalyzeXlsx)) "AnalyzeOnly immediately honors OperationCancelState without creating output"
    }
    finally { $mockResume.Dispose() }

    if ($PortableOnly) {
        Write-Host "Portable verification: PASS = $passCount, FAIL = $failCount"
        if ($failCount -gt 0) { exit 1 }
        return
    }

    Write-Host "`n=== 5. Multi-Table Performance CSV Dataset Generation & Bat->PS1 End-to-End Execution ===" -ForegroundColor Cyan
    $csvDir = Join-Path $workDir 'aurora_csv_fixture'
    New-Item -ItemType Directory -Path $csvDir -Force | Out-Null

    # 5.1 users.csv (UTF-8 BOM, 200 rows)
    $uLines = New-Object System.Collections.Generic.List[string]
    $uLines.Add('id,user_code,plan,region,email,created_at')
    $plans = @('STANDARD','STANDARD','STANDARD','STANDARD','STANDARD','STANDARD','STANDARD','PRO','PRO','ENTERPRISE')
    $regions = @('Tokyo','Osaka','Nagoya','Fukuoka','Sapporo')
    for ($i = 1; $i -le 200; $i++) {
        $pl = $plans[($i - 1) % $plans.Count]
        $rg = $regions[($i - 1) % $regions.Count]
        $dt = (Get-Date '2026-01-01 09:00:00').AddDays($i % 180).AddHours($i % 12).ToString('yyyy-MM-dd HH:mm:ss')
        $uLines.Add("$i,USR$('{0:D5}' -f $i),$pl,$rg,user$i@example.jp,$dt")
    }
    [System.IO.File]::WriteAllLines((Join-Path $csvDir 'users.csv'), $uLines, (New-Object System.Text.UTF8Encoding($true)))

    # 5.2 orders.csv (UTF-8, 1200 rows: Whale user_id=1 has 350 orders, 5 orphan user_ids 9901..9905, peak hour 14:00, burst day, high NULL note, large JSON)
    $oLines = New-Object System.Collections.Generic.List[string]
    $oLines.Add('id,user_id,status,amount,created_at,note,payload_json')
    $statuses = @('PAID','PAID','PAID','PAID','PAID','PAID','PAID','PAID','PAID','PAID','PAID','PAID',
                  'SHIPPED','SHIPPED','SHIPPED','SHIPPED','SHIPPED',
                  'PENDING','PENDING',
                  'CANCELLED')
    $bigJson = '{"items":[' + ('{"sku":"A123","desc":"高性能テスト商品データ"},' * 120) + '{"sku":"END"}]}'
    $rng = New-Object System.Random 42
    for ($i = 1; $i -le 1200; $i++) {
        if ($i -le 350) { $uid = 1 }                    # Super-User / Whale! (350 orders -> severe skew + fanout!)
        elseif ($i -le 355) { $uid = 9900 + ($i - 350) } # 5 Orphan FK rows!
        else { $uid = 2 + (($i * 7) % 199) }

        $st = $statuses[($i - 1) % $statuses.Count]
        if ($i -le 80) { $amt = 95000 + ($i * 150) }    # Outliers
        elseif ($i -le 95) { $amt = -500 }              # Negative refunds
        elseif ($i -le 115) { $amt = 0 }                # Zero amounts
        else { $amt = 1000 + $rng.Next(0, 6000) }

        # Burst day 2026-08-15 (80 orders on one day!), peak hour 14:00
        if ($i -le 80) {
            $dtStr = (Get-Date '2026-08-15 14:00:00').AddMinutes($i % 59).ToString('yyyy-MM-dd HH:mm:ss')
        }
        else {
            $hr = if (($i % 3) -eq 0) { 14 } else { 8 + ($i % 12) }
            $dtStr = (Get-Date '2026-04-01 00:00:00').AddDays($i % 150).AddHours($hr).AddMinutes($i % 60).ToString('yyyy-MM-dd HH:mm:ss')
        }

        $note = if (($i % 10) -eq 0) { '特記事項あり' } else { '' } # 90% NULL
        $json = if ($i -eq 1) { '"' + ($bigJson -replace '"', '""') + '"' } else { '"{""ok"":true}"' }
        $oLines.Add("$i,$uid,$st,$amt,$dtStr,$note,$json")
    }
    [System.IO.File]::WriteAllLines((Join-Path $csvDir 'orders.csv'), $oLines, (New-Object System.Text.UTF8Encoding($false)))

    # 5.3 order_items.csv (Shift-JIS CP932! Multiline quoted fields + Japanese!)
    $oiLines = New-Object System.Collections.Generic.List[string]
    $oiLines.Add('id,order_id,product_id,qty,item_memo')
    for ($i = 1; $i -le 300; $i++) {
        $oid = 1 + (($i - 1) % 300)
        $prodId = 1 + (($i - 1) % 25)
        $qty = 1 + ($i % 5)
        $memo = if ($i -eq 5) { "`"配送先注意、`r`n午後指定`"" } else { '通常配送' }
        $oiLines.Add("$i,$oid,$prodId,$qty,$memo")
    }
    [System.IO.File]::WriteAllLines((Join-Path $csvDir 'order_items.csv'), $oiLines, [System.Text.Encoding]::GetEncoding(932))

    # 5.4 m_products.csv (Master table, 25 rows)
    $pLines = New-Object System.Collections.Generic.List[string]
    $pLines.Add('id,product_name,category,price,is_active')
    $cats = @('電子機器','書籍','食品','家電','雑貨')
    for ($i = 1; $i -le 25; $i++) {
        $pLines.Add("$i,商品_$i,$($cats[$i % 5]),$(500 * $i),$(if ($i -le 22) { 1 } else { 0 })")
    }
    [System.IO.File]::WriteAllLines((Join-Path $csvDir 'm_products.csv'), $pLines, (New-Object System.Text.UTF8Encoding($true)))

    # 5.5 audit_logs.csv (100 rows: 100% NULL col + Constant col + 1 ragged row!)
    $aLines = New-Object System.Collections.Generic.List[string]
    $aLines.Add('id,env_name,action_type,legacy_trace_id,logged_at')
    for ($i = 1; $i -le 100; $i++) {
        $act = if ($i % 4 -eq 0) { 'UPDATE' } else { 'SELECT' }
        $dt = (Get-Date '2026-06-01 10:00:00').AddHours($i).ToString('yyyy-MM-dd HH:mm:ss')
        if ($i -eq 50) { $aLines.Add("$i,prod,$act") } # ragged row!
        else { $aLines.Add("$i,prod,$act,,$dt") }
    }
    [System.IO.File]::WriteAllLines((Join-Path $csvDir 'audit_logs.csv'), $aLines, (New-Object System.Text.UTF8Encoding($true)))

    # 5.6 empty_staging.csv (0 rows -> Empty table high warning!)
    [System.IO.File]::WriteAllLines((Join-Path $csvDir 'empty_staging.csv'), @('id,batch_key,created_at'), (New-Object System.Text.UTF8Encoding($true)))

    # Direct analyzer ground-truth verification
    $an = [AuroraAnalyzer.CsvAnalysisEngine]::AnalyzeFolder($csvDir)
    Assert-True ($an.TableCount -eq 6) "Analyzed exact 6 CSV tables"
    Assert-True ($an.TotalRows -eq 1825) "Total rows exact match: $($an.TotalRows) == 1825"
    $oiTbl = $an.Tables | Where-Object { $_.TableName -eq 'order_items' }
    Assert-True ($oiTbl.EncodingName -eq 'Shift-JIS (CP932)' -and $oiTbl.RowCount -eq 300) "Auto-detected Shift-JIS (CP932) and parsed multiline quoted CSV accurately ($($oiTbl.EncodingName), $($oiTbl.RowCount) rows)"
    $audTbl = $an.Tables | Where-Object { $_.TableName -eq 'audit_logs' }
    Assert-True ($audTbl.RaggedRowCount -eq 1) "Detected exact 1 ragged CSV row in audit_logs"
    $ordRel = $an.Relationships | Where-Object { $_.ParentTable -eq 'users' -and $_.ChildTable -eq 'orders' } | Select-Object -First 1
    Assert-True ($null -ne $ordRel -and $ordRel.OrphanRows -eq 5 -and $ordRel.FanOutMax -eq 350) "Detected FK users.id->orders.user_id with 5 orphan rows & Whale FanOutMax=350"
    Assert-True (@($an.Warnings | Where-Object { $_.Category -eq 'データ不足' -and $_.TableName -eq 'empty_staging' }).Count -ge 1) "Detected Empty Table warning for empty_staging"
    Assert-True (@($an.Warnings | Where-Object { $_.Category -eq 'ホットキー・偏り' -and $_.TableName -eq 'orders' -and $_.ColumnName -eq 'user_id' }).Count -ge 1) "Detected Hot-Key Skew warning on orders.user_id"
    Assert-True (@($an.Warnings | Where-Object { $_.Category -eq '大容量ペイロード' -and $_.TableName -eq 'orders' -and $_.ColumnName -eq 'payload_json' }).Count -ge 1) "Detected Large Payload warning on orders.payload_json"
    Assert-True (@($an.Warnings | Where-Object { $_.Category -eq '全NULLカラム' -and $_.TableName -eq 'audit_logs' -and $_.ColumnName -eq 'legacy_trace_id' }).Count -ge 1) "Detected 100% NULL column warning on audit_logs.legacy_trace_id"

    # Execute TWO-STAGE .bat -> .ps1 invocation (Excel COM: Default 4 sheets & Detailed 9 sheets)
    $excelBefore = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $outCom = Join-Path $workDir 'Aurora_Report_COM.xlsx'
    $batCmd = "`"$batPath`" -Mode AnalyzeOnly -NoGui -InputFolder `"$csvDir`" -OutputPath `"$outCom`" -ExcelEngine Com"
    $batOut = cmd.exe /c $batCmd 2>&1
    $batExit = $LASTEXITCODE
    Assert-True ($batExit -eq 0 -and (Test-Path -LiteralPath $outCom)) "Two-stage Run_AuroraCsvAnalyzer.bat -> .ps1 (Excel COM Default 4-sheet) exited 0 and created report ($outCom)"
    if ($batExit -ne 0) { Write-Host ($batOut -join "`n") -ForegroundColor Red }

    $outComDetail = Join-Path $workDir 'Aurora_Report_COM_Detail.xlsx'
    $batOutDetail = cmd.exe /c "`"$batPath`" -Mode AnalyzeOnly -NoGui -DetailedAnalysis -InputFolder `"$csvDir`" -OutputPath `"$outComDetail`" -ExcelEngine Com" 2>&1
    Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $outComDetail)) "Two-stage Run_AuroraCsvAnalyzer.bat -> .ps1 (Excel COM Detailed 9-sheet) exited 0 and created report"
    if ($LASTEXITCODE -ne 0) { Write-Host ($batOutDetail -join "`n") -ForegroundColor Red }

    Start-Sleep -Milliseconds 500
    $excelAfter = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $leakedExcel = @($excelAfter | Where-Object { $excelBefore -notcontains $_ })
    Assert-True ($leakedExcel.Count -eq 0) "Zero lingering EXCEL.EXE COM processes after generation"

    # Also test OpenXML Fallback engine via .bat (Default 4 sheets & Detailed 9 sheets)
    $outXml = Join-Path $workDir 'Aurora_Report_OpenXML.xlsx'
    $batOut2 = cmd.exe /c "`"$batPath`" -Mode AnalyzeOnly -NoGui -InputFolder `"$csvDir`" -OutputPath `"$outXml`" -ExcelEngine OpenXml" 2>&1
    Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $outXml)) "Two-stage Run_AuroraCsvAnalyzer.bat -> .ps1 (OpenXML fallback Default 4-sheet) exited 0 and created report"
    if ($LASTEXITCODE -ne 0) { Write-Host ($batOut2 -join "`n") -ForegroundColor Red }

    $outXmlDetail = Join-Path $workDir 'Aurora_Report_OpenXML_Detail.xlsx'
    $batOut2Detail = cmd.exe /c "`"$batPath`" -Mode AnalyzeOnly -NoGui -DetailedAnalysis -InputFolder `"$csvDir`" -OutputPath `"$outXmlDetail`" -ExcelEngine OpenXml" 2>&1
    Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $outXmlDetail)) "Two-stage Run_AuroraCsvAnalyzer.bat -> .ps1 (OpenXML fallback Detailed 9-sheet) exited 0 and created report"
    if ($LASTEXITCODE -ne 0) { Write-Host ($batOut2Detail -join "`n") -ForegroundColor Red }

    Write-Host "`n=== 6. Deep OOXML Verification (Default 4 Sheets vs Detailed 9 Sheets, Header Term, Rich Contents, Font/Colors/Charts) ===" -ForegroundColor Cyan
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $coreSheets = @('01_サマリー','02_テーブル一覧','03_カラム分析')
    $detailOnlySheets = @('04_分布・割合分析','05_数値統計・ヒストグラム','06_時系列分析','07_リレーション・ファンアウト','08_性能試験ガイド・警告')
    $indexSheetName = '09_インデックス・統計設定'
    $defaultSheets = $coreSheets + $indexSheetName
    $allSheets = $coreSheets + $detailOnlySheets + $indexSheetName

    $auditTargets = @(
        @{ Name = 'Excel COM (Default 4-sheet)';      Path = $outCom;       Detailed = $false; MinCharts = 5 },
        @{ Name = 'OpenXML Fallback (Default 4-sheet)'; Path = $outXml;     Detailed = $false; MinCharts = 1 },
        @{ Name = 'Excel COM (Detailed 9-sheet)';     Path = $outComDetail; Detailed = $true;  MinCharts = 9 },
        @{ Name = 'OpenXML Fallback (Detailed 9-sheet)'; Path = $outXmlDetail; Detailed = $true; MinCharts = 1 }
    )
    foreach ($pair in $auditTargets) {
        $z = [System.IO.Compression.ZipFile]::OpenRead($pair.Path)
        try {
            $wbEntry = $z.GetEntry('xl/workbook.xml')
            $wbSr = New-Object System.IO.StreamReader($wbEntry.Open()); $wbText = $wbSr.ReadToEnd(); $wbSr.Dispose()
            $stEntry = $z.GetEntry('xl/styles.xml')
            $stSr = New-Object System.IO.StreamReader($stEntry.Open()); $stText = $stSr.ReadToEnd(); $stSr.Dispose()

            $wbDoc = New-Object System.Xml.XmlDocument
            $wbDoc.LoadXml($wbText)
            $nsmWb = New-Object System.Xml.XmlNamespaceManager (New-Object System.Xml.NameTable)
            $nsmWb.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $actualSheetNames = @($wbDoc.SelectNodes('//x:sheets/x:sheet', $nsmWb) | ForEach-Object { $_.GetAttribute('name') })

            if ($pair.Detailed) {
                $exactMatch = ($actualSheetNames.Count -eq 9) -and (($actualSheetNames -join '|') -ceq ($allSheets -join '|'))
                Assert-True $exactMatch "[$($pair.Name)] Exact 9 worksheets present (got: $($actualSheetNames -join ', '))"
            }
            else {
                $exactMatch = ($actualSheetNames.Count -eq 4) -and (($actualSheetNames -join '|') -ceq ($defaultSheets -join '|'))
                $noneDetail = $true
                foreach ($dn in $detailOnlySheets) { if ($actualSheetNames -contains $dn) { $noneDetail = $false } }
                Assert-True ($exactMatch -and $noneDetail) "[$($pair.Name)] Default mode outputs 4 worksheets (01/02/03/09) and omits 04-08 (got: $($actualSheetNames -join ', '))"
            }

            # Read sheet1/2/3 + sharedStrings to verify header terminology and enriched detailed content
            $allText123 = ''
            foreach ($ze in $z.Entries | Where-Object { $_.FullName -match '^xl/(sharedStrings|worksheets/sheet[123])\.xml$' }) {
                $sr = New-Object System.IO.StreamReader($ze.Open()); $allText123 += $sr.ReadToEnd(); $sr.Dispose()
            }
            Assert-True (($allText123 -notmatch 'エグゼクティブサマリー') -and ($allText123 -match '性能試験用データ分析レポート — サマリー')) "[$($pair.Name)] 01_サマリー header uses 'サマリー' (no 'エグゼクティブサマリー')"
            Assert-True (($allText123 -match '推定役割別テーブル構成サマリー') -and ($allText123 -match 'データ型別カラム構成') -and ($allText123 -match '主要警告・リスクサマリー') -and ($allText123 -match '推定ACU目安')) "[$($pair.Name)] 01_サマリー includes enriched KPIs, role/type breakdowns, and risk highlights"
            Assert-True (($allText123 -match '最小行長\(B\)') -and ($allText123 -match '推定InnoDBページ数') -and ($allText123 -match 'データ型構成') -and ($allText123 -match '日時データ期間') -and ($allText123 -match 'JMeter並列適性')) "[$($pair.Name)] 02_テーブル一覧 includes enriched detailed table metrics"
            Assert-True (($allText123 -match '列順') -and ($allText123 -match '有効件数') -and ($allText123 -match '正規化エントロピー') -and ($allText123 -match '上位値分布 \(Top5\)') -and ($allText123 -match '型別詳細統計') -and ($allText123 -match 'リレーション推定')) "[$($pair.Name)] 03_カラム分析 includes enriched detailed column metrics"

            Assert-True ($stText -match 'Meiryo UI') "[$($pair.Name)] Meiryo UI font verified in xl/styles.xml"
            Assert-True ($stText -match '333333') "[$($pair.Name)] Exact Dark Gray (#333333) verified in xl/styles.xml"
            Assert-True ($stText -match '1A2B4C') "[$($pair.Name)] Exact Midnight Navy (#1A2B4C) verified in xl/styles.xml (NO BGR inversion!)"
            Assert-True ($stText -match '800020') "[$($pair.Name)] Exact Burgundy (#800020) verified in xl/styles.xml (NO BGR inversion!)"

            $chartEntries = @($z.Entries | Where-Object { $_.FullName -match '^xl/charts/chart\d+\.xml$' })
            Assert-True ($chartEntries.Count -ge $pair.MinCharts) "[$($pair.Name)] Native Excel charts embedded (count=$($chartEntries.Count) >= $($pair.MinCharts))"
            if ($chartEntries.Count -gt 0) {
                $cSr = New-Object System.IO.StreamReader($chartEntries[0].Open()); $cText = $cSr.ReadToEnd(); $cSr.Dispose()
                Assert-True ($cText -match 'Meiryo UI') "[$($pair.Name)] Embedded chart XML uses Meiryo UI font"
            }
        }
        finally { $z.Dispose() }
    }

    Write-Host "`n=== 7. Windows Forms GUI Mode Changes & Run Button ===" -ForegroundColor Cyan
    $guiReport = Join-Path $workDir 'Aurora_Report_GUI.xlsx'
    $notice = @{ Caption = ''; Text = '' }
    $recordNotice = {
        param($owner, $text, $caption, $icon)
        $notice.Caption = $caption
        $notice.Text = $text
    }.GetNewClosure()
    $guiForm = New-AnalyzerGuiForm -InitialRegistryRoot $testRegRoot -InitialInputFolder $csvDir -InitialOutputPath $guiReport -ShowMessage $recordNotice
    try {
        Assert-True ($null -ne $guiForm -and $guiForm.Font.Name -eq 'Meiryo UI') "GUI dialog instantiates cleanly with Meiryo UI font"
        Assert-True ($guiForm.Controls.Count -ge 6) "GUI dialog contains all mode, path, A5M2 DB, progress, and action controls"

        $modeGroup = $guiForm.Controls | Where-Object Text -eq '1. 実行モード選択'
        $directOption = $guiForm.Controls.Find('DirectAnalyzeMode', $true)[0]
        $fullOption = $modeGroup.Controls | Where-Object Text -like 'A5M2*'
        $exportOption = $modeGroup.Controls | Where-Object Text -eq 'CSV一括出力のみ'
        $analyzeOption = $modeGroup.Controls | Where-Object Text -like '既存CSV*'
        $pathGroup = $guiForm.Controls | Where-Object Text -like '2. 入力フォルダ*'
        $inputField = $pathGroup.Controls | Where-Object Text -eq $csvDir
        $outputField = $pathGroup.Controls | Where-Object Text -eq $guiReport
        $dbGroup = $guiForm.Controls | Where-Object Text -like '3. A5:*'
        $openReport = $guiForm.Controls | Where-Object Text -like '完了後にExcel*'
        $detailedChk = $guiForm.Controls.Find('DetailedAnalysis', $true)[0]
        $resumeChk = $guiForm.Controls.Find('ResumeExport', $true)[0]
        $compareOption = $guiForm.Controls.Find('CompareMode', $true)[0]
        $runButton = $guiForm.Controls | Where-Object Text -eq '実行開始'
        $cancelButton = $guiForm.Controls.Find('CancelButton', $true)[0]

        $guiForm.Show() # Button.PerformClick() requires a visible, selectable control.
        $openReport.Checked = $false
        Assert-True ($null -ne $detailedChk -and -not $detailedChk.Checked -and $detailedChk.Right -lt $runButton.Left) "GUI includes DetailedAnalysis checkbox, unchecked by default, with zero overlap against Run button (Right=$($detailedChk.Right) < $($runButton.Left))"
        Assert-True ($null -ne $resumeChk -and $null -ne $cancelButton -and -not $cancelButton.Enabled) "GUI includes ResumeExport checkbox and initially disabled CancelButton"
        Assert-True ($analyzeOption.Checked -and -not $dbGroup.Enabled -and $outputField.Enabled -and -not $resumeChk.Enabled -and $detailedChk.Enabled) "AnalyzeOnly is selected initially with ResumeExport disabled and DetailedAnalysis enabled"
        $directOption.Checked = $true
        Assert-True ($dbGroup.Visible -and $dbGroup.Enabled -and -not $inputField.Enabled -and $outputField.Enabled -and $openReport.Enabled -and -not $resumeChk.Enabled -and $detailedChk.Enabled) "DirectAnalyze enables DB, report settings, and DetailedAnalysis while disabling CSV folder input and ResumeExport"
        $fullOption.Checked = $true
        Assert-True ($dbGroup.Enabled -and $inputField.Enabled -and $outputField.Enabled -and $openReport.Enabled -and $resumeChk.Enabled -and $detailedChk.Enabled) "ExportAndAnalyze enables DB, folder, report settings, DetailedAnalysis, and ResumeExport"
        $exportOption.Checked = $true
        Assert-True ($dbGroup.Enabled -and $inputField.Enabled -and -not $outputField.Enabled -and -not $openReport.Enabled -and $resumeChk.Enabled -and -not $detailedChk.Enabled) "ExportOnly disables report settings and DetailedAnalysis while keeping ResumeExport enabled"
        $compareOption.Checked = $true
        Assert-True (-not $detailedChk.Enabled -and $outputField.Enabled) "CompareAnalysis disables DetailedAnalysis checkbox"
        $analyzeOption.Checked = $true
        Assert-True (-not $dbGroup.Enabled -and $inputField.Enabled -and $outputField.Enabled -and $openReport.Enabled -and -not $resumeChk.Enabled -and $detailedChk.Enabled) "Switching back to AnalyzeOnly restores report settings and DetailedAnalysis"

        $inputField.Text = ''
        $runButton.PerformClick()
        Assert-True ($notice.Caption -eq '入力チェック') "Run with an empty input folder shows the validation message"
        $inputField.Text = $csvDir
        $runButton.PerformClick()
        Assert-True ($notice.Caption -eq '完了' -and (Test-Path -LiteralPath $guiReport) -and $runButton.Enabled -and -not $cancelButton.Enabled) "Run analyzes the CSV fixture and creates default 4-sheet report ($($notice.Text))"

        $zGuiDef = [System.IO.Compression.ZipFile]::OpenRead($guiReport)
        try {
            $wbGuiDef = New-Object System.Xml.XmlDocument
            $srG = New-Object System.IO.StreamReader($zGuiDef.GetEntry('xl/workbook.xml').Open()); $wbGuiDef.LoadXml($srG.ReadToEnd()); $srG.Dispose()
            $nsmG = New-Object System.Xml.XmlNamespaceManager (New-Object System.Xml.NameTable); $nsmG.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $guiDefSheets = @($wbGuiDef.SelectNodes('//x:sheets/x:sheet', $nsmG) | ForEach-Object { $_.GetAttribute('name') })
            Assert-True ($guiDefSheets.Count -eq 4 -and ($guiDefSheets -join '|') -ceq ($defaultSheets -join '|')) "GUI run with DetailedAnalysis unchecked outputs exact 4 default sheets ($($guiDefSheets -join ', '))"
        }
        finally { $zGuiDef.Dispose() }

        # Check DetailedAnalysis in GUI and verify 9 sheets are output
        $guiReportDetail = Join-Path $workDir 'Aurora_Report_GUI_Detail.xlsx'
        $outputField.Text = $guiReportDetail
        $detailedChk.Checked = $true
        $runButton.PerformClick()
        Assert-True ($notice.Caption -eq '完了' -and (Test-Path -LiteralPath $guiReportDetail) -and $runButton.Enabled) "GUI run with DetailedAnalysis checked succeeds ($($notice.Text))"
        $zGuiDet = [System.IO.Compression.ZipFile]::OpenRead($guiReportDetail)
        try {
            $wbGuiDet = New-Object System.Xml.XmlDocument
            $srG2 = New-Object System.IO.StreamReader($zGuiDet.GetEntry('xl/workbook.xml').Open()); $wbGuiDet.LoadXml($srG2.ReadToEnd()); $srG2.Dispose()
            $nsmG2 = New-Object System.Xml.XmlNamespaceManager (New-Object System.Xml.NameTable); $nsmG2.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $guiDetSheets = @($wbGuiDet.SelectNodes('//x:sheets/x:sheet', $nsmG2) | ForEach-Object { $_.GetAttribute('name') })
            Assert-True ($guiDetSheets.Count -eq 9 -and ($guiDetSheets -join '|') -ceq ($allSheets -join '|')) "GUI run with DetailedAnalysis checked outputs all 9 sheets ($($guiDetSheets -join ', '))"
        }
        finally { $zGuiDet.Dispose() }
    }
    finally { $guiForm.Dispose() }

    # GUI DirectAnalyze end-to-end test against live mock MySQL 8.4.7 server (no CSV output!)
    $guiDirectDir = Join-Path $workDir 'gui_direct_out'
    New-Item -ItemType Directory -Path $guiDirectDir -Force | Out-Null
    $guiDirectReport = Join-Path $guiDirectDir 'Aurora_Direct_GUI.xlsx'
    $guiDirectMock = New-Object AuroraTestMock.MockMySql84Server('rsa', 'SuperSecret84!')
    try {
        $guiDirectList = Join-Path $workDir 'gui_direct.a5dblist'
        [IO.File]::WriteAllLines($guiDirectList, @('[DatabaseList]', "直接検証DB=ProviderName=MySQL;ServerName=127.0.0.1;Port=$($guiDirectMock.Port);Database=mockdb;UserName=tester;UseSSL=False"), [Text.Encoding]::UTF8)
        $directNotice = @{ Caption = ''; Text = '' }
        $recordDirectNotice = {
            param($owner, $text, $caption, $icon)
            $directNotice.Caption = $caption
            $directNotice.Text = $text
        }.GetNewClosure()
        $directForm = New-AnalyzerGuiForm -InitialRegistryRoot $testRegRoot -InitialA5DbListPath $guiDirectList -InitialA5DbName '直接検証DB' -InitialOutputPath '' -InitialMode 'DirectAnalyze' -ShowMessage $recordDirectNotice
        try {
            $dRadio = $directForm.Controls.Find('DirectAnalyzeMode', $true)[0]
            $dPathGroup = $directForm.Controls | Where-Object Text -like '2. 入力フォルダ*'
            $dPathBoxes = @($dPathGroup.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] } | Sort-Object Top)
            $dInBox = $dPathBoxes[0]
            $dOutBox = $dPathBoxes[1]
            $dDbGroup = $directForm.Controls | Where-Object Text -like '3. A5:*'
            $dDbPassBox = $dDbGroup.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] -and $_.UseSystemPasswordChar } | Sort-Object Left | Select-Object -First 1
            $dOpenChk = $directForm.Controls | Where-Object Text -like '完了後にExcel*'
            $dRunBtn = $directForm.Controls | Where-Object Text -eq '実行開始'

            $directForm.Show()
            $dOpenChk.Checked = $false
            Assert-True ($dRadio.Checked -and $dDbGroup.Enabled -and -not $dInBox.Enabled -and $dOutBox.Enabled) "GUI initializes cleanly in DirectAnalyze mode with CSV folder disabled"

            $dRunBtn.PerformClick()
            Assert-True ($directNotice.Caption -eq '入力チェック') "GUI DirectAnalyze with empty output path shows validation message"

            $dOutBox.Text = $guiDirectReport
            $dDbPassBox.Text = 'SuperSecret84!'
            $dRunBtn.PerformClick()
            $guiDirectCsvs = @(Get-ChildItem -LiteralPath $guiDirectDir -Filter '*.csv' -Recurse).Count
            Assert-True ($directNotice.Caption -eq '完了' -and (Test-Path -LiteralPath $guiDirectReport) -and $guiDirectCsvs -eq 0 -and $dRunBtn.Enabled) "GUI DirectAnalyze connects via A5M2 profile and creates Excel report with 0 CSV files ($($directNotice.Text))"
        }
        finally { $directForm.Dispose() }
    }
    finally { $guiDirectMock.Dispose() }

    Write-Host "`n=== 8. Before/After Analysis File Comparison Engine, CLI (.bat), OOXML & GUI Tests ===" -ForegroundColor Cyan
    # Build Before fixture (add legacy_temp.csv so we also test deleted table detection)
    $cmpBeforeDir = Join-Path $workDir 'cmp_before_csv'
    $cmpAfterDir  = Join-Path $workDir 'cmp_after_csv'
    New-Item -ItemType Directory -Path $cmpBeforeDir -Force | Out-Null
    New-Item -ItemType Directory -Path $cmpAfterDir  -Force | Out-Null

    Copy-Item -LiteralPath (Join-Path $csvDir 'users.csv')         -Destination (Join-Path $cmpBeforeDir 'users.csv')
    Copy-Item -LiteralPath (Join-Path $csvDir 'orders.csv')        -Destination (Join-Path $cmpBeforeDir 'orders.csv')
    Copy-Item -LiteralPath (Join-Path $csvDir 'order_items.csv')   -Destination (Join-Path $cmpBeforeDir 'order_items.csv')
    Copy-Item -LiteralPath (Join-Path $csvDir 'm_products.csv')    -Destination (Join-Path $cmpBeforeDir 'm_products.csv')
    Copy-Item -LiteralPath (Join-Path $csvDir 'audit_logs.csv')    -Destination (Join-Path $cmpBeforeDir 'audit_logs.csv')
    Copy-Item -LiteralPath (Join-Path $csvDir 'empty_staging.csv') -Destination (Join-Path $cmpBeforeDir 'empty_staging.csv')
    [System.IO.File]::WriteAllLines((Join-Path $cmpBeforeDir 'legacy_temp.csv'), @('id,code', '1,OLD_A', '2,OLD_B'), (New-Object System.Text.UTF8Encoding($true)))

    # 8.1 Unchanged tables in After: m_products.csv (25 rows) & empty_staging.csv (0 rows)
    Copy-Item -LiteralPath (Join-Path $cmpBeforeDir 'm_products.csv')    -Destination (Join-Path $cmpAfterDir 'm_products.csv')
    Copy-Item -LiteralPath (Join-Path $cmpBeforeDir 'empty_staging.csv') -Destination (Join-Path $cmpAfterDir 'empty_staging.csv')

    # 8.2 In-place UPDATED table (same 200 rows, plan & created_at modified -> 更新（データ更新）)
    $uAfterLines = [System.IO.File]::ReadAllLines((Join-Path $cmpBeforeDir 'users.csv'), (New-Object System.Text.UTF8Encoding($true)))
    for ($i = 1; $i -le 20; $i++) {
        $uAfterLines[$i] = $uAfterLines[$i] -replace ',STANDARD,', ',PRO,'
        $uAfterLines[$i] = $uAfterLines[$i] -replace '2026-\d\d-\d\d \d\d:\d\d:\d\d$', '2026-11-24 23:55:00'
    }
    [System.IO.File]::WriteAllLines((Join-Path $cmpAfterDir 'users.csv'), $uAfterLines, (New-Object System.Text.UTF8Encoding($true)))

    # 8.3 Pure row-ADDED table (order_items: 300 -> 400 rows, +100 pure INSERTs -> 追加（レコード増加）)
    $oiAfterLines = New-Object System.Collections.Generic.List[string]
    foreach ($ln in [System.IO.File]::ReadAllLines((Join-Path $cmpBeforeDir 'order_items.csv'), [System.Text.Encoding]::GetEncoding(932))) {
        $oiAfterLines.Add($ln)
    }
    for ($i = 301; $i -le 400; $i++) {
        $oiAfterLines.Add("$i,$((1 + ($i % 300))),$((1 + ($i % 25))),$((1 + ($i % 5))),通常配送")
    }
    [System.IO.File]::WriteAllLines((Join-Path $cmpAfterDir 'order_items.csv'), $oiAfterLines, [System.Text.Encoding]::GetEncoding(932))

    # 8.4 Row-ADDED + In-Place UPDATED table (orders: 1200 -> 1250 rows AND existing PENDING updated to PAID -> 追加・更新)
    $oAfterLines = New-Object System.Collections.Generic.List[string]
    $pendingConverted = 0
    foreach ($ln in [System.IO.File]::ReadAllLines((Join-Path $cmpBeforeDir 'orders.csv'), (New-Object System.Text.UTF8Encoding($false)))) {
        if ($pendingConverted -lt 30 -and $ln -match ',PENDING,') {
            $oAfterLines.Add(($ln -replace ',PENDING,', ',PAID,'))
            $pendingConverted++
        }
        else {
            $oAfterLines.Add($ln)
        }
    }
    for ($i = 1201; $i -le 1250; $i++) {
        $oAfterLines.Add("$i,10,PAID,3200,2026-11-24 15:00:00,,`"{`"`"ok`"`":true}`"")
    }
    [System.IO.File]::WriteAllLines((Join-Path $cmpAfterDir 'orders.csv'), $oAfterLines, (New-Object System.Text.UTF8Encoding($false)))

    # 8.5 Row-DECREASED table (audit_logs: 100 -> 70 rows -> 更新（レコード減少） + Alert!)
    $aBeforeLines = [System.IO.File]::ReadAllLines((Join-Path $cmpBeforeDir 'audit_logs.csv'), (New-Object System.Text.UTF8Encoding($true)))
    [System.IO.File]::WriteAllLines((Join-Path $cmpAfterDir 'audit_logs.csv'), ($aBeforeLines | Select-Object -First 71), (New-Object System.Text.UTF8Encoding($true)))

    # 8.6 Brand-new table (new_batch_results: not in Before, 45 rows in After -> 追加（新規テーブル）)
    $nbLines = New-Object System.Collections.Generic.List[string]
    $nbLines.Add('id,job_name,elapsed_ms,executed_at')
    for ($i = 1; $i -le 45; $i++) {
        $nbLines.Add("$i,NIGHTLY_BATCH,$(120 + $i * 5),2026-11-24 02:00:00")
    }
    [System.IO.File]::WriteAllLines((Join-Path $cmpAfterDir 'new_batch_results.csv'), $nbLines, (New-Object System.Text.UTF8Encoding($true)))
    # Note: legacy_temp.csv is intentionally absent in After -> 削除（テーブル消失） + Alert!

    # Generate Before (both COM & OpenXML, default 4-sheet) and After (COM & OpenXML, default 4-sheet) + Detailed 9-sheet comparison parity
    $beforeComXlsx = Join-Path $workDir 'Before_Analysis_COM.xlsx'
    $beforeXmlXlsx = Join-Path $workDir 'Before_Analysis_XML.xlsx'
    $afterComXlsx  = Join-Path $workDir 'After_Analysis_COM.xlsx'
    $afterXmlXlsx  = Join-Path $workDir 'After_Analysis_XML.xlsx'
    $beforeDetXlsx = Join-Path $workDir 'Before_Analysis_Detail.xlsx'
    $afterDetXlsx  = Join-Path $workDir 'After_Analysis_Detail.xlsx'

    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $cmpBeforeDir -ExcelOutputPath $beforeComXlsx -Engine 'Com'
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $cmpBeforeDir -ExcelOutputPath $beforeXmlXlsx -Engine 'OpenXml'
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $cmpAfterDir  -ExcelOutputPath $afterComXlsx  -Engine 'Com'
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $cmpAfterDir  -ExcelOutputPath $afterXmlXlsx  -Engine 'OpenXml'
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $cmpBeforeDir -ExcelOutputPath $beforeDetXlsx -Engine 'OpenXml' -DetailedAnalysis
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $cmpAfterDir  -ExcelOutputPath $afterDetXlsx  -Engine 'OpenXml' -DetailedAnalysis

    # 8.7 Cross-engine identity test (Before COM vs Before OpenXML, and Default 4-sheet vs Detailed 9-sheet -> 0 false positives!)
    $sameCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($beforeComXlsx, $beforeXmlXlsx)
    Assert-True ($sameCmp.TotalUniqueTableCount -eq 7 -and $sameCmp.UnchangedTableCount -eq 7 -and $sameCmp.UpdatedSheetCount -eq 0 -and $sameCmp.AddedSheetCount -eq 0 -and $sameCmp.DeletedTableCount -eq 0) "Cross-engine identical comparison (COM vs OpenXML, default 4-sheet) yields 0 false positives (7/7 unchanged)"
    $crossDetailSameCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($beforeComXlsx, $beforeDetXlsx)
    Assert-True ($crossDetailSameCmp.TotalUniqueTableCount -eq 7 -and $crossDetailSameCmp.UnchangedTableCount -eq 7 -and $crossDetailSameCmp.UpdatedSheetCount -eq 0 -and $crossDetailSameCmp.AddedSheetCount -eq 0) "Cross-mode identical comparison (default 4-sheet COM vs detailed 9-sheet OpenXML) yields 0 false positives (7/7 unchanged)"
    $detCmpRes = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($beforeDetXlsx, $afterDetXlsx)
    Assert-True ($detCmpRes.TotalUniqueTableCount -eq 8 -and $detCmpRes.UnchangedTables.Count -eq 2 -and $detCmpRes.AddedTables.Count -eq 3 -and $detCmpRes.UpdatedTables.Count -eq 3 -and $detCmpRes.DeletedTables.Count -eq 1) "Detailed 9-sheet Before/After comparison matches exact bucket counts (Unchanged=2, Added=3, Updated=3, Deleted=1)"

    # 8.8 Full Before vs After classification accuracy verification
    $cmpRes = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($beforeComXlsx, $afterComXlsx)
    Assert-True ($cmpRes.TotalUniqueTableCount -eq 8) "Comparison detects exact 8 unique tables (7 before, 7 after)"
    $tProducts = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'm_products' }
    $tEmpty    = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'empty_staging' }
    $tUsers    = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'users' }
    $tItems    = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'order_items' }
    $tOrders   = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'orders' }
    $tAudit    = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'audit_logs' }
    $tNew      = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'new_batch_results' }
    $tLegacy   = $cmpRes.AllTables | Where-Object { $_.TableName -eq 'legacy_temp' }

    Assert-True ($tProducts.PrimaryStatus -eq '変更なし' -and $tProducts.IsUnchanged) "m_products classified as 変更なし despite cross-table RowShare/SizeShare shifts"
    Assert-True ($tEmpty.PrimaryStatus -eq '変更なし' -and $tEmpty.IsUnchanged) "empty_staging (0->0 rows) classified as 変更なし"
    Assert-True ($tUsers.PrimaryStatus -eq '更新（データ更新）' -and $tUsers.IsUpdated -and $tUsers.RowDelta -eq 0 -and $tUsers.ChangedColumnCount -ge 2) "users (same 200 rows, plan & created_at updated) classified as 更新（データ更新）"
    Assert-True ($tItems.PrimaryStatus -eq '追加（レコード増加）' -and $tItems.IsAdded -and -not $tItems.IsUpdated -and $tItems.RowDelta -eq 100) "order_items (+100 pure inserts) classified as 追加（レコード増加）"
    Assert-True ($tOrders.PrimaryStatus -eq '追加・更新' -and $tOrders.IsAdded -and $tOrders.IsUpdated -and $tOrders.RowDelta -eq 50) "orders (+50 inserts + existing PENDING->PAID update) classified as 追加・更新"
    Assert-True ($tAudit.PrimaryStatus -eq '更新（レコード減少）' -and $tAudit.IsUpdated -and $tAudit.HasAlert -and $tAudit.RowDelta -eq -30) "audit_logs (-30 rows) classified as 更新（レコード減少） with Burgundy alert"
    Assert-True ($tNew.PrimaryStatus -eq '追加（新規テーブル）' -and $tNew.IsNewTable -and $tNew.IsAdded -and $tNew.AfterRows -eq 45) "new_batch_results classified as 追加（新規テーブル）"
    Assert-True ($tLegacy.PrimaryStatus -eq '削除（テーブル消失）' -and $tLegacy.IsDeleted -and $tLegacy.HasAlert) "legacy_temp classified as 削除（テーブル消失） with Burgundy alert"
    Assert-True ($cmpRes.UnchangedTables.Count -eq 2 -and $cmpRes.AddedTables.Count -eq 3 -and $cmpRes.UpdatedTables.Count -eq 3 -and $cmpRes.DeletedTables.Count -eq 1) "Sheet bucket counts exact (Unchanged=2, Added=3, Updated=3, Deleted=1)"

    # 8.9 Negative validation tests (invalid extension / missing workbook sheets)
    $badXlsx = Join-Path $workDir 'not_analysis.xlsx'
    $badZip = [System.IO.Compression.ZipFile]::Open($badXlsx, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $e1 = $badZip.CreateEntry('xl/workbook.xml'); $sw = New-Object System.IO.StreamWriter($e1.Open()); $sw.Write('<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'); $sw.Dispose()
        $e2 = $badZip.CreateEntry('xl/_rels/workbook.xml.rels'); $sw2 = New-Object System.IO.StreamWriter($e2.Open()); $sw2.Write('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'); $sw2.Dispose()
    }
    finally { $badZip.Dispose() }
    $badErr = ''
    try { $null = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($badXlsx, $afterComXlsx) }
    catch { $badErr = $_.Exception.Message }
    Assert-True ($badErr -match '02_テーブル一覧') "Invalid analysis workbook produces clear Japanese diagnostic error ($badErr)"

    # 8.10 Two-stage .bat -> .ps1 -Mode CompareAnalysis (both COM & OpenXML)
    $excelBeforeCmp = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $diffComOut = Join-Path $workDir 'Diff_Report_COM.xlsx'
    $diffXmlOut = Join-Path $workDir 'Diff_Report_OpenXML.xlsx'

    $batCmpCom = cmd.exe /c "`"$batPath`" -Mode CompareAnalysis -NoGui -BeforeAnalysisPath `"$beforeComXlsx`" -AfterAnalysisPath `"$afterComXlsx`" -OutputPath `"$diffComOut`" -ExcelEngine Com" 2>&1
    Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $diffComOut)) "Two-stage .bat CompareAnalysis (Excel COM) exited 0 and created comparison report"
    if ($LASTEXITCODE -ne 0) { Write-Host ($batCmpCom -join "`n") -ForegroundColor Red }

    Start-Sleep -Milliseconds 500
    $excelAfterCmp = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $leakedCmpExcel = @($excelAfterCmp | Where-Object { $excelBeforeCmp -notcontains $_ })
    Assert-True ($leakedCmpExcel.Count -eq 0) "Zero lingering EXCEL.EXE COM processes after comparison report generation"

    $batCmpXml = cmd.exe /c "`"$batPath`" -Mode CompareAnalysis -NoGui -BeforeAnalysisPath `"$beforeXmlXlsx`" -AfterAnalysisPath `"$afterXmlXlsx`" -OutputPath `"$diffXmlOut`" -ExcelEngine OpenXml" 2>&1
    Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $diffXmlOut)) "Two-stage .bat CompareAnalysis (OpenXML fallback) exited 0 and created comparison report"
    if ($LASTEXITCODE -ne 0) { Write-Host ($batCmpXml -join "`n") -ForegroundColor Red }

    # 8.11 Deep OOXML verification of Comparison Excel reports (8 Sheets, Meiryo UI, #333333 / #1A2B4C / #800020, Charts, Cell Contents)
    $expectedCmpSheets = @(
        '01_比較サマリー', '02_全テーブル比較一覧', '03_更新のあったテーブル',
        '04_追加のあったテーブル', '05_変更のなかったテーブル', '06_カラム・統計差分詳細',
        '07_全カラム比較一覧', '08_性能・DB・時系列・品質変化'
    )
    foreach ($pair in @(@{ Name = 'Compare COM'; Path = $diffComOut; MinCharts = 5 }, @{ Name = 'Compare OpenXML'; Path = $diffXmlOut; MinCharts = 1 })) {
        $z = [System.IO.Compression.ZipFile]::OpenRead($pair.Path)
        try {
            $wbSr = New-Object System.IO.StreamReader($z.GetEntry('xl/workbook.xml').Open()); $wbText = $wbSr.ReadToEnd(); $wbSr.Dispose()
            $stSr = New-Object System.IO.StreamReader($z.GetEntry('xl/styles.xml').Open()); $stText = $stSr.ReadToEnd(); $stSr.Dispose()

            $allCmpSheets = $true
            foreach ($sn in $expectedCmpSheets) { if ($wbText -notmatch [regex]::Escape($sn)) { $allCmpSheets = $false } }
            Assert-True $allCmpSheets "[$($pair.Name)] All 8 Japanese comparison worksheets exist in xl/workbook.xml"
            Assert-True ($stText -match 'Meiryo UI') "[$($pair.Name)] Meiryo UI font verified in xl/styles.xml"
            Assert-True ($stText -match '333333') "[$($pair.Name)] Exact Dark Gray (#333333) verified in xl/styles.xml"
            Assert-True ($stText -match '1A2B4C') "[$($pair.Name)] Exact Midnight Navy (#1A2B4C) verified in xl/styles.xml"
            Assert-True ($stText -match '800020') "[$($pair.Name)] Exact Burgundy (#800020) verified in xl/styles.xml"

            $chartEntries = @($z.Entries | Where-Object { $_.FullName -match '^xl/charts/chart\d+\.xml$' })
            Assert-True ($chartEntries.Count -ge $pair.MinCharts) "[$($pair.Name)] Native comparison charts embedded (count=$($chartEntries.Count) >= $($pair.MinCharts))"
            if ($chartEntries.Count -gt 0) {
                $cSr = New-Object System.IO.StreamReader($chartEntries[0].Open()); $cText = $cSr.ReadToEnd(); $cSr.Dispose()
                Assert-True ($cText -match 'Meiryo UI') "[$($pair.Name)] Comparison chart XML uses Meiryo UI font"
            }

            # Verify sheet content routing (updated/added/unchanged tables + changed/unchanged columns + diagnostics)
            $allXmlText = ''
            foreach ($ze in $z.Entries | Where-Object { $_.FullName -match '^xl/(sharedStrings|worksheets/sheet[345678])\.xml$' }) {
                $sr = New-Object System.IO.StreamReader($ze.Open()); $allXmlText += $sr.ReadToEnd(); $sr.Dispose()
            }
            Assert-True ($allXmlText -match 'users' -and $allXmlText -match 'new_batch_results' -and $allXmlText -match 'm_products' -and $allXmlText -match 'legacy_temp') "[$($pair.Name)] All categorized table names present in comparison workbook XML"
            Assert-True ($allXmlText -match '変更なし' -and $allXmlText -match 'ハッシュ完全一致' -and $allXmlText -match '性能リスク・警告の推移') "[$($pair.Name)] Sheets 05/07/08 include unchanged column/table evidence and deep diagnostic sections"
        }
        finally { $z.Dispose() }
    }

    # 8.12 Windows Forms GUI CompareAnalysis mode end-to-end test
    $guiDiffOut = Join-Path $workDir 'Diff_Report_GUI.xlsx'
    $cmpNotice = @{ Caption = ''; Text = '' }
    $recordCmpNotice = {
        param($owner, $text, $caption, $icon)
        $cmpNotice.Caption = $caption
        $cmpNotice.Text = $text
    }.GetNewClosure()
    $cmpForm = New-AnalyzerGuiForm -InitialRegistryRoot $testRegRoot -InitialBeforeAnalysisPath $beforeComXlsx -InitialAfterAnalysisPath $afterComXlsx -InitialOutputPath $guiDiffOut -ShowMessage $recordCmpNotice
    try {
        $cmpRadio  = $cmpForm.Controls.Find('CompareMode', $true)[0]
        $cmpGroup  = $cmpForm.Controls.Find('CompareGroup', $true)[0]
        $beforeBox = $cmpForm.Controls.Find('BeforeAnalysisPath', $true)[0]
        $afterBox  = $cmpForm.Controls.Find('AfterAnalysisPath', $true)[0]
        $swapBtn   = $cmpForm.Controls.Find('SwapCompareFiles', $true)[0]
        $dbGrp     = $cmpForm.Controls | Where-Object Text -like '3. A5:*'
        $openChk   = $cmpForm.Controls | Where-Object Text -like '完了後にExcel*'
        $runBtn    = $cmpForm.Controls | Where-Object Text -eq '実行開始'

        $cmpForm.Show()
        $openChk.Checked = $false
        Assert-True ($cmpRadio.Checked -and $cmpGroup.Visible -and -not $dbGrp.Visible) "GUI initializes in CompareAnalysis mode when Before/After analysis paths are given"

        $swapBtn.PerformClick()
        Assert-True ($beforeBox.Text -eq $afterComXlsx -and $afterBox.Text -eq $beforeComXlsx) "Swap button cleanly exchanges Before and After analysis file paths"
        $swapBtn.PerformClick()

        $beforeBox.Text = ''
        $runBtn.PerformClick()
        Assert-True ($cmpNotice.Caption -eq '入力チェック') "CompareAnalysis run with missing Before file shows validation message"

        $beforeBox.Text = $beforeComXlsx
        $runBtn.PerformClick()
        Assert-True ($cmpNotice.Caption -eq '完了' -and (Test-Path -LiteralPath $guiDiffOut) -and $runBtn.Enabled) "GUI CompareAnalysis run creates comparison Excel report cleanly"
    }
    finally { $cmpForm.Dispose() }

    Write-Host "`n=== 9. WCAG Contrast, Monotone Design, Chart Integrity & Hardening Regressions ===" -ForegroundColor Cyan

    function Get-HexContrastRatio {
        param([string]$Hex1, [string]$Hex2)
        function Get-RelLum([string]$h) {
            if ([string]::IsNullOrEmpty($h)) { return 1.0 }
            $s = $h.TrimStart('#').ToUpperInvariant()
            if ($s.Length -eq 8) { $s = $s.Substring(2) }
            if ($s.Length -ne 6) { return 0.0 }
            $r = [Convert]::ToInt32($s.Substring(0, 2), 16) / 255.0
            $g = [Convert]::ToInt32($s.Substring(2, 2), 16) / 255.0
            $b = [Convert]::ToInt32($s.Substring(4, 2), 16) / 255.0
            $lr = if ($r -le 0.03928) { $r / 12.92 } else { [Math]::Pow(($r + 0.055) / 1.055, 2.4) }
            $lg = if ($g -le 0.03928) { $g / 12.92 } else { [Math]::Pow(($g + 0.055) / 1.055, 2.4) }
            $lb = if ($b -le 0.03928) { $b / 12.92 } else { [Math]::Pow(($b + 0.055) / 1.055, 2.4) }
            return (0.2126 * $lr) + (0.7152 * $lg) + (0.0722 * $lb)
        }
        $l1 = Get-RelLum $Hex1
        $l2 = Get-RelLum $Hex2
        $hi = [Math]::Max($l1, $l2)
        $lo = [Math]::Min($l1, $l2)
        return ($hi + 0.05) / ($lo + 0.05)
    }

    function Test-WorkbookVisualAudit {
        param([string]$Label, [string]$XlsxPath, [bool]$IsAnalysisWorkbook = $true, [bool]$IsComWorkbook = $true, [bool]$HasDetailedSheets = $false)
        $z = [System.IO.Compression.ZipFile]::OpenRead($XlsxPath)
        try {
            $nsm = New-Object System.Xml.XmlNamespaceManager (New-Object System.Xml.NameTable)
            $nsm.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $nsm.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $nsm.AddNamespace('c', 'http://schemas.openxmlformats.org/drawingml/2006/chart')

            # Shared strings
            $sst = @()
            $ssEntry = $z.GetEntry('xl/sharedStrings.xml')
            if ($null -ne $ssEntry) {
                $ssDoc = New-Object System.Xml.XmlDocument
                $sr = New-Object System.IO.StreamReader($ssEntry.Open()); $ssDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
                foreach ($si in $ssDoc.SelectNodes('//x:si', $nsm)) {
                    $sst += $si.InnerText
                }
            }

            # Styles
            $stDoc = New-Object System.Xml.XmlDocument
            $sr = New-Object System.IO.StreamReader($z.GetEntry('xl/styles.xml').Open()); $stText = $sr.ReadToEnd(); $sr.Dispose()
            $stDoc.LoadXml($stText)

            $fonts = @()
            foreach ($fn in $stDoc.SelectNodes('//x:fonts/x:font', $nsm)) {
                $nameNode = $fn.SelectSingleNode('x:name', $nsm)
                $colNode  = $fn.SelectSingleNode('x:color', $nsm)
                $rgb = if ($null -ne $colNode -and $colNode.HasAttribute('rgb')) { $colNode.GetAttribute('rgb').ToUpperInvariant() } else { 'FF000000' }
                if ($rgb.Length -eq 8) { $rgb = $rgb.Substring(2) }
                $fonts += [PSCustomObject]@{
                    Name = if ($null -ne $nameNode) { $nameNode.GetAttribute('val') } else { '' }
                    Rgb  = $rgb
                }
            }

            $fills = @()
            foreach ($fl in $stDoc.SelectNodes('//x:fills/x:fill', $nsm)) {
                $pf = $fl.SelectSingleNode('x:patternFill', $nsm)
                $pt = if ($null -ne $pf) { $pf.GetAttribute('patternType') } else { 'none' }
                $fg = if ($null -ne $pf) { $pf.SelectSingleNode('x:fgColor', $nsm) } else { $null }
                $rgb = 'FFFFFF'
                if ($pt -eq 'solid' -and $null -ne $fg -and $fg.HasAttribute('rgb')) {
                    $raw = $fg.GetAttribute('rgb').ToUpperInvariant()
                    if ($raw -ne '00000000') { $rgb = if ($raw.Length -eq 8) { $raw.Substring(2) } else { $raw } }
                }
                $fills += [PSCustomObject]@{ Pattern = $pt; Rgb = $rgb }
            }

            $xfs = @()
            foreach ($xf in $stDoc.SelectNodes('//x:cellXfs/x:xf', $nsm)) {
                $xfs += [PSCustomObject]@{
                    FontId = if ($xf.HasAttribute('fontId')) { [int]$xf.GetAttribute('fontId') } else { 0 }
                    FillId = if ($xf.HasAttribute('fillId')) { [int]$xf.GetAttribute('fillId') } else { 0 }
                }
            }

            Assert-True ($stText -notmatch 'F9ECEF|EAEDF2') "[$Label] Zero banned same-color-family tint fills (#F9ECEF / #EAEDF2) in xl/styles.xml"

            $lowContrastCount = 0
            $nonMeiryoCount   = 0
            $whiteOnNavyCount = 0
            $burgundyCount    = 0
            $falseOptimalWarn = 0
            $brokenFmtCount   = 0
            $has00TimeText    = $false
            $coercedTimeFloat = 0

            # Map sheet names to targets
            $wbDoc = New-Object System.Xml.XmlDocument
            $sr = New-Object System.IO.StreamReader($z.GetEntry('xl/workbook.xml').Open()); $wbDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
            $relDoc = New-Object System.Xml.XmlDocument
            $sr = New-Object System.IO.StreamReader($z.GetEntry('xl/_rels/workbook.xml.rels').Open()); $relDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
            $relMap = @{}
            foreach ($rn in $relDoc.DocumentElement.ChildNodes) {
                $relMap[$rn.GetAttribute('Id')] = $rn.GetAttribute('Target').TrimStart('/')
            }

            foreach ($shNode in $wbDoc.SelectNodes('//x:sheets/x:sheet', $nsm)) {
                $shName = $shNode.GetAttribute('name')
                $rid = $shNode.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
                $target = $relMap[$rid]
                if (-not $target.StartsWith('xl/')) { $target = 'xl/' + $target }
                $shEntry = $z.GetEntry($target)
                if ($null -eq $shEntry) { continue }
                $shDoc = New-Object System.Xml.XmlDocument
                $sr = New-Object System.IO.StreamReader($shEntry.Open()); $shDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()

                foreach ($cNode in $shDoc.SelectNodes('//x:sheetData/x:row/x:c', $nsm)) {
                    $cType = $cNode.GetAttribute('t')
                    $valStr = ''
                    if ($cType -eq 'inlineStr') {
                        $valStr = $cNode.InnerText
                    }
                    elseif ($cType -eq 's') {
                        $vNode = $cNode.SelectSingleNode('x:v', $nsm)
                        if ($null -ne $vNode) {
                            $siIdx = [int]$vNode.InnerText
                            if ($siIdx -ge 0 -and $siIdx -lt $sst.Count) { $valStr = $sst[$siIdx] }
                        }
                    }
                    else {
                        $vNode = $cNode.SelectSingleNode('x:v', $nsm)
                        if ($null -ne $vNode) { $valStr = $vNode.InnerText }
                    }
                    if ([string]::IsNullOrEmpty($valStr)) { continue }

                    $sIdx = if ($cNode.HasAttribute('s')) { [int]$cNode.GetAttribute('s') } else { 0 }
                    if ($sIdx -ge 0 -and $sIdx -lt $xfs.Count) {
                        $xf = $xfs[$sIdx]
                        $fn = $fonts[$xf.FontId]
                        $fl = $fills[$xf.FillId]
                        if (-not [string]::IsNullOrEmpty($fn.Name) -and $fn.Name -ne 'Meiryo UI') { $nonMeiryoCount++ }
                        $cr = Get-HexContrastRatio $fn.Rgb $fl.Rgb
                        if ($cr -lt 4.5) { $lowContrastCount++ }
                        if ($fn.Rgb -eq 'FFFFFF' -and $fl.Rgb -eq '1A2B4C') { $whiteOnNavyCount++ }
                        if ($fn.Rgb -eq '800020') {
                            $burgundyCount++
                            if ($valStr -match '最適') { $falseOptimalWarn++ }
                        }
                    }

                    if ($valStr -match '(^|\s)02 MB\b|111倍|\b61/51\b|^#(NAME\?|VALUE!|REF!|DIV/0!)$') {
                        $brokenFmtCount++
                    }
                    if ($shName -eq '06_時系列分析') {
                        if ($valStr -eq '00:00') { $has00TimeText = $true }
                        $cRef = $cNode.GetAttribute('r')
                        if ($cRef -match '^A\d+$' -and [string]::IsNullOrEmpty($cType)) {
                            $numTmp = 0.0
                            if ([double]::TryParse($valStr, [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$numTmp) -and $numTmp -ge 0.0 -and $numTmp -lt 1.0) {
                                $coercedTimeFloat++
                            }
                        }
                    }
                }
            }

            Assert-True ($nonMeiryoCount -eq 0) "[$Label] 100% of populated cells use Meiryo UI font (non-Meiryo=$nonMeiryoCount)"
            Assert-True ($lowContrastCount -eq 0) "[$Label] 100% of populated cells meet WCAG AA contrast >= 4.5:1 (lowContrast=$lowContrastCount)"
            Assert-True ($whiteOnNavyCount -gt 0) "[$Label] Crisp White (#FFFFFF) on Midnight Navy (#1A2B4C) headers verified ($whiteOnNavyCount cells)"
            Assert-True ($burgundyCount -gt 0) "[$Label] Burgundy (#800020) warning cells actually applied ($burgundyCount cells)"
            Assert-True ($falseOptimalWarn -eq 0) "[$Label] Zero false Burgundy warnings on positive ratings like '最適 (高並列対応)'"
            Assert-True ($brokenFmtCount -eq 0) "[$Label] Zero broken C# format artifacts ('02 MB', '111倍', '61/51') or Excel errors"

            if ($IsAnalysisWorkbook -and $IsComWorkbook -and $HasDetailedSheets) {
                Assert-True ($has00TimeText -and $coercedTimeFloat -eq 0) "[$Label] 06_時系列分析 preserves '00:00' text verbatim without Excel float coercion"
            }

            if ($IsComWorkbook) {
                $brokenCharts = 0
                foreach ($ce in $z.Entries | Where-Object { $_.FullName -match '^xl/charts/chart\d+\.xml$' }) {
                    $cDoc = New-Object System.Xml.XmlDocument
                    $sr = New-Object System.IO.StreamReader($ce.Open()); $cDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
                    $sers = $cDoc.SelectNodes('//c:ser', $nsm)
                    if ($sers.Count -ge 4) {
                        $singleCellCount = 0
                        foreach ($sn in $sers) {
                            $fNode = $sn.SelectSingleNode('c:val//c:f', $nsm)
                            if ($null -ne $fNode -and $fNode.InnerText -notmatch ':') { $singleCellCount++ }
                        }
                        if ($singleCellCount -eq $sers.Count) { $brokenCharts++ }
                    }
                }
                Assert-True ($brokenCharts -eq 0) "[$Label] Zero PowerShell COM Range-unrolled single-cell series charts"
            }
        }
        finally { $z.Dispose() }
    }

    Test-WorkbookVisualAudit -Label 'Analysis COM (Default 4-sheet)'      -XlsxPath $outCom       -IsAnalysisWorkbook $true  -IsComWorkbook $true  -HasDetailedSheets $false
    Test-WorkbookVisualAudit -Label 'Analysis OpenXML (Default 4-sheet)'  -XlsxPath $outXml       -IsAnalysisWorkbook $true  -IsComWorkbook $false -HasDetailedSheets $false
    Test-WorkbookVisualAudit -Label 'Analysis COM (Detailed 9-sheet)'     -XlsxPath $outComDetail -IsAnalysisWorkbook $true  -IsComWorkbook $true  -HasDetailedSheets $true
    Test-WorkbookVisualAudit -Label 'Analysis OpenXML (Detailed 9-sheet)' -XlsxPath $outXmlDetail -IsAnalysisWorkbook $true  -IsComWorkbook $false -HasDetailedSheets $true
    Test-WorkbookVisualAudit -Label 'Compare COM'                         -XlsxPath $diffComOut   -IsAnalysisWorkbook $false -IsComWorkbook $true  -HasDetailedSheets $false
    Test-WorkbookVisualAudit -Label 'Compare OpenXML'                     -XlsxPath $diffXmlOut   -IsAnalysisWorkbook $false -IsComWorkbook $false -HasDetailedSheets $false

    # 9.1 Analyzer accuracy regressions (junction table role, dotted email, single-digit slash date, new table AlertNote)
    Assert-True ($oiTbl.InferredRole -eq '中間・関連テーブル') "order_items (2 FK columns, 5 cols) inferred as 中間・関連テーブル (got: $($oiTbl.InferredRole))"
    Assert-True ($tNew.AlertNote -eq '正常') "New table without warnings has AlertNote='正常' (got: '$($tNew.AlertNote)')"

    $edgeCsvDir = Join-Path $workDir 'edge_types_csv'
    New-Item -ItemType Directory -Path $edgeCsvDir -Force | Out-Null
    [System.IO.File]::WriteAllLines((Join-Path $edgeCsvDir 'contacts.csv'), @(
        'id,email,created_at',
        '1,taro.yamada@example.jp,2026/1/5 9:05:00',
        '2,hanako.sato@sub.example.co.jp,2026/12/31 23:59:59'
    ), (New-Object System.Text.UTF8Encoding($true)))
    $edgeAn = [AuroraAnalyzer.CsvAnalysisEngine]::AnalyzeFolder($edgeCsvDir)
    $edgeEmailCol = $edgeAn.Tables[0].Columns | Where-Object { $_.ColumnName -eq 'email' }
    $edgeDateCol  = $edgeAn.Tables[0].Columns | Where-Object { $_.ColumnName -eq 'created_at' }
    Assert-True ($edgeEmailCol.InferredType -eq 'メールアドレス') "Dotted email (taro.yamada@example.jp) inferred as メールアドレス (got: $($edgeEmailCol.InferredType))"
    Assert-True ($edgeDateCol.InferredType -eq '日時 (DateTime)') "Single-digit slash datetime (2026/1/5 9:05:00) inferred as 日時 (DateTime) (got: $($edgeDateCol.InferredType))"

    # 9.1b Fast-path parser regressions: padded dates, slash-hour fallback, fractions, UTF-8 bytes, leading zeros, buffer-straddle CSV
    $fastDir = Join-Path $workDir 'fastpath_csv'
    New-Item -ItemType Directory -Path $fastDir -Force | Out-Null
    $yama = [string]([char]0x5C71) + [char]0x7530
    $fastUtf8 = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllLines((Join-Path $fastDir 'fast.csv'), @(
        'id,code,amount,created_at,label,note',
        "1,007,2e1,2026-04-01 14:00:00,$yama,memo",
        '2,00123,+15,2026/04/01 9:05:00,plain,',
        '3,000,1.5,2026-04-01T14:00:00.123Z,plain,\N',
        '4,00,-3,2026-04-01,plain,NULL',
        '5,08,20,2026-04-01 14:00:00.5,plain,(null)'
    ), $fastUtf8)
    $widePath = Join-Path $fastDir 'wide.csv'
    $wideFs = New-Object System.IO.FileStream($widePath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    $wideWriter = New-Object System.IO.StreamWriter($wideFs, $fastUtf8)
    $wideWriter.NewLine = "`r`n"
    $wideWriter.WriteLine('id,blob,tail')
    $wideChars = New-Object char[] 70010
    for ($wi = 0; $wi -lt $wideChars.Length; $wi++) { $wideChars[$wi] = 'B' }
    $wideChars[65523] = '"'
    $wideChars[65524] = '"'
    $wideChars[100] = ','
    $wideChars[200] = "`n"
    $wideWriter.Write('1,"')
    $wideWriter.Write($wideChars, 0, $wideChars.Length)
    $wideWriter.WriteLine('",tail')
    $wideWriter.WriteLine('2,short,x')
    $wideWriter.Dispose()
    $fastAn = [AuroraAnalyzer.CsvAnalysisEngine]::AnalyzeFolder($fastDir)
    $fastTbl = $fastAn.Tables | Where-Object { $_.TableName -eq 'fast' }
    $wideTbl = $fastAn.Tables | Where-Object { $_.TableName -eq 'wide' }
    $fastDate = $fastTbl.Columns | Where-Object { $_.ColumnName -eq 'created_at' }
    $fastAmt = $fastTbl.Columns | Where-Object { $_.ColumnName -eq 'amount' }
    $fastCode = $fastTbl.Columns | Where-Object { $_.ColumnName -eq 'code' }
    $fastLabel = $fastTbl.Columns | Where-Object { $_.ColumnName -eq 'label' }
    $fastNote = $fastTbl.Columns | Where-Object { $_.ColumnName -eq 'note' }
    $wideBlob = $wideTbl.Columns | Where-Object { $_.ColumnName -eq 'blob' }
    $fastMin = New-Object System.DateTime 2026, 4, 1, 0, 0, 0, ([System.DateTimeKind]::Utc)
    $fastMax = (New-Object System.DateTime 2026, 4, 1, 14, 0, 0, ([System.DateTimeKind]::Utc)).AddTicks(5000000)
    Assert-True ($fastTbl.RowCount -eq 5 -and $fastTbl.RaggedRowCount -eq 0 -and $fastTbl.RowMultisetHash -eq '4d46d6e4df74917cbc84dee93faa3a74e50ba34d3cb2f7f960aced09ce6a8edd') "Fast-path sample keeps row count and row-multiset hash"
    Assert-True ($fastDate.InferredType -eq '日時 (DateTime)' -and $fastDate.PeakDay -eq '2026-04-01' -and $fastDate.PeakDayCount -eq 5 -and $fastDate.HourlyCounts[14] -eq 3 -and $fastDate.HourlyCounts[9] -eq 1 -and $fastDate.HasTimeComponent) "Padded, fractional, Z, and unpadded slash hours stay on 2026-04-01 with H14=3 and H9=1"
    Assert-True ($fastDate.MinDate.Ticks -eq $fastMin.Ticks -and $fastDate.MaxDate.Ticks -eq $fastMax.Ticks -and $fastDate.MinDate.Kind -eq [DateTimeKind]::Utc) "Fast-path dates keep UTC kind and exact ticks for midnight and .5 seconds"
    Assert-True ($fastAmt.IsNumeric -and [math]::Abs($fastAmt.NumSum - 53.5) -lt 0.0000001 -and -not $fastCode.IsNumeric -and $fastCode.InferredType -eq '文字列 (VARCHAR)') "2e1/+15/1.5 sum to 53.5 while leading-zero codes stay non-numeric"
    Assert-True ($fastLabel.MaxByteLen -eq 6 -and $fastLabel.NonAsciiCount -eq 1 -and $fastNote.NullCount -eq 4) "UTF-8 byte length of 山田 is 6 and NULL tokens stay excluded from values"
    Assert-True ($wideTbl.RowCount -eq 2 -and $wideTbl.ColumnCount -eq 3 -and $wideTbl.RaggedRowCount -eq 0 -and $wideBlob.MaxCharLen -eq 70009 -and $wideBlob.MultilineCount -eq 1 -and $wideTbl.RowMultisetHash -eq '6bae71939fdc7e1ecd2ab265bfe0b637af85a66ff7cd64d1174abdb3ba9f551c') "Quoted field straddling the 65536-char buffer keeps one record, an escaped quote, and the following column"

    # 9.1c Statistical definition regressions: sub-day span, zero-inflated outliers, 0/1 fence, histogram totals, metric glossary
    $statDir = Join-Path $workDir 'stat_defs_csv'
    New-Item -ItemType Directory -Path $statDir -Force | Out-Null
    $statLines = New-Object System.Collections.Generic.List[string]
    $statLines.Add('id,score,amount,observed_at')
    for ($i = 1; $i -le 16; $i++) { $statLines.Add("$i,0,0,2026-05-01 10:00:00") }
    for ($i = 17; $i -le 20; $i++) { $statLines.Add("$i,1,0,2026-05-01 10:30:00") }
    $statLines.Add('21,0,100000,2026-05-01 12:00:00')
    $statLines.Add('22,0,100000,2026-05-01 12:00:00')
    [System.IO.File]::WriteAllLines((Join-Path $statDir 'measures.csv'), $statLines, (New-Object System.Text.UTF8Encoding($true)))
    $histLines = @(
        'id,measure',
        '1,1',
        '2,2',
        '3,3',
        '4,4',
        '5,5',
        '6,10',
        '7,10',
        '8,10'
    )
    [System.IO.File]::WriteAllLines((Join-Path $statDir 'hist.csv'), $histLines, (New-Object System.Text.UTF8Encoding($true)))
    $statAn = [AuroraAnalyzer.CsvAnalysisEngine]::AnalyzeFolder($statDir)
    $meas = $statAn.Tables | Where-Object { $_.TableName -eq 'measures' }
    $histTbl = $statAn.Tables | Where-Object { $_.TableName -eq 'hist' }
    $scoreCol = $meas.Columns | Where-Object { $_.ColumnName -eq 'score' }
    $amountCol = $meas.Columns | Where-Object { $_.ColumnName -eq 'amount' }
    $whenCol = $meas.Columns | Where-Object { $_.ColumnName -eq 'observed_at' }
    $histCol = $histTbl.Columns | Where-Object { $_.ColumnName -eq 'measure' }
    $histSum = 0L
    foreach ($bin in $histCol.Histogram) { $histSum += [long]$bin.Count }
    $insightText = $statAn.AuroraInsights -join "`n"
    Assert-True ([math]::Abs($whenCol.DateSpanDays - (2.0 / 24.0)) -lt 0.0001 -and $whenCol.DateSpanDays -lt 1.0 -and $meas.PrimaryDateRange -match '時間' -and $whenCol.DetailStatsSummary -match '時間') "Sub-day datetime span stays at 2 hours and is not rounded up to 1 day (span=$($whenCol.DateSpanDays), range=$($meas.PrimaryDateRange))"
    Assert-True ($scoreCol.IsNumeric -and $scoreCol.OutlierRate -eq 0 -and $scoreCol.AlertNote -notmatch '外れ値') "A 0/1 column with a collapsed IQR is not treated as outliers (rate=$($scoreCol.OutlierRate))"
    Assert-True ($amountCol.OutlierCount -eq 2 -and $amountCol.OutlierRate -ge 0.05 -and $amountCol.AlertNote -match '外れ値') "Zero-inflated spikes are outliers when IQR is 0 (count=$($amountCol.OutlierCount), rate=$($amountCol.OutlierRate))"
    Assert-True ($histCol.Histogram.Count -gt 0 -and $histSum -eq $histCol.NonNullCount) "Histogram bin counts sum to the numeric row count ($histSum == $($histCol.NonNullCount))"
    Assert-True ($insightText -match '指標の読み方' -and $insightText -match '30%' -and $insightText -match 'Buffer Pool' -and $insightText -match '抽出推定は 0 列' -and $insightText -match '1日未満を1日にしません') "Summary insights state the actual NULL, ACU, sampling, and duration rules"

    # 9.2 Atomic comparison export preservation on cancel + relative OutputPath resolution
    $atomicTarget = Join-Path $workDir 'existing_compare.xlsx'
    [System.IO.File]::WriteAllText($atomicTarget, 'PREVIOUS_GOOD_CONTENT')
    $preCancelled = New-Object AuroraAnalyzer.OperationCancelState
    $preCancelled.Cancel()
    $cancelThrew = $false
    try {
        $null = Export-ComparisonReport -Comparison $cmpRes -OutputPath $atomicTarget -Engine 'OpenXml' -CancelState $preCancelled
    }
    catch [System.OperationCanceledException] { $cancelThrew = $true }
    Assert-True ($cancelThrew -and ([System.IO.File]::ReadAllText($atomicTarget) -eq 'PREVIOUS_GOOD_CONTENT')) "Cancelled Export-ComparisonReport leaves pre-existing output file completely intact (atomic staging)"

    Push-Location $workDir
    try {
        $relName = 'relative_cmp_out.xlsx'
        $null = Export-ComparisonReport -Comparison $cmpRes -OutputPath $relName -Engine 'OpenXml'
        Assert-True (Test-Path -LiteralPath (Join-Path $workDir $relName)) "Export-ComparisonReport resolves relative -OutputPath cleanly"
    }
    finally { Pop-Location }

    # 9.3 SSH_ASKPASS batch metacharacter escaping & ProcessOutputDrain non-blocking drain
    $tmpAskCmd = Join-Path $workDir 'test_askpass_safe.cmd'
    [System.IO.File]::WriteAllText($tmpAskCmd, "@echo off`r`nsetlocal EnableDelayedExpansion`r`necho(!A5_SSH_SECRET!`r`n", [System.Text.Encoding]::ASCII)
    $nastySecret = 'p@ss&word|test<1>2^3%PATH%!var!(paren)"quote&&echo HACKED'
    $apPsi = New-Object System.Diagnostics.ProcessStartInfo
    $apPsi.FileName = 'cmd.exe'
    $apPsi.Arguments = '/c "' + $tmpAskCmd + '"'
    $apPsi.UseShellExecute = $false
    $apPsi.RedirectStandardOutput = $true
    $apPsi.RedirectStandardError = $true
    $apPsi.CreateNoWindow = $true
    $apPsi.EnvironmentVariables['A5_SSH_SECRET'] = $nastySecret
    $apProc = [System.Diagnostics.Process]::Start($apPsi)
    $apOut = $apProc.StandardOutput.ReadToEnd().TrimEnd("`r", "`n")
    $apErr = $apProc.StandardError.ReadToEnd()
    $apProc.WaitForExit()
    Assert-True ($apOut -ceq $nastySecret -and [string]::IsNullOrEmpty($apErr)) "SSH_ASKPASS delayed-expansion batch preserves metacharacters without shell injection"

    $drPsi = New-Object System.Diagnostics.ProcessStartInfo
    $drPsi.FileName = 'cmd.exe'
    $drPsi.Arguments = '/c "for /L %i in (1,1,400) do @echo STDOUT_LINE_%i && echo STDERR_MARKER 1>&2"'
    $drPsi.UseShellExecute = $false
    $drPsi.RedirectStandardOutput = $true
    $drPsi.RedirectStandardError = $true
    $drPsi.CreateNoWindow = $true
    $drProc = [System.Diagnostics.Process]::Start($drPsi)
    $drDrain = New-Object AuroraAnalyzer.ProcessOutputDrain
    $drDrain.Attach($drProc)
    $drExited = $drProc.WaitForExit(15000)
    if ($drExited) { $drProc.WaitForExit() }
    $drErr = $drDrain.GetStderrText()
    Assert-True ($drExited -and $drErr -match 'STDERR_MARKER') "ProcessOutputDrain drains high-volume stdout/stderr asynchronously without pipe deadlock"

    Write-Host "`n=== 10. DirectDB (No-CSV) Before/After Rich Comparison, CustomXML Snapshot, Hidden-Update, DB Metadata & Legacy Fallback ===" -ForegroundColor Cyan

    # 10.1 Rich Aurora MySQL 8.4.7 Mock Server with full information_schema + SHOW GLOBAL STATUS/VARIABLES + Before/After phases
    $richMockCs = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

namespace AuroraTestMock
{
    public class RichDirectDbMockServer : IDisposable
    {
        private TcpListener _listener;
        private Thread _thread;
        private volatile bool _stop;
        public int Port { get; private set; }
        public string Phase { get; set; } // "before" or "after"

        public RichDirectDbMockServer()
        {
            Phase = "before";
            _listener = new TcpListener(IPAddress.Loopback, 0);
            _listener.Start();
            Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
            _thread = new Thread(RunLoop);
            _thread.IsBackground = true;
            _thread.Start();
        }

        private void RunLoop()
        {
            while (!_stop)
            {
                try
                {
                    if (!_listener.Pending()) { Thread.Sleep(15); continue; }
                    using (TcpClient client = _listener.AcceptTcpClient())
                    {
                        try { HandleClient(client); }
                        catch (IOException) { }
                        catch (SocketException) { }
                    }
                }
                catch { break; }
            }
        }

        private void HandleClient(TcpClient client)
        {
            NetworkStream ns = client.GetStream();
            byte seq = 0;
            byte[] nonce = Encoding.ASCII.GetBytes("12345678901234567890");
            using (MemoryStream ms = new MemoryStream())
            {
                ms.WriteByte(0x0A);
                byte[] ver = Encoding.ASCII.GetBytes("8.4.7-aurora-rich\0");
                ms.Write(ver, 0, ver.Length);
                ms.Write(new byte[] { 1, 0, 0, 0 }, 0, 4);
                ms.Write(nonce, 0, 8);
                ms.WriteByte(0x00);
                ushort lowCaps = 0xA20D;
                ms.WriteByte((byte)(lowCaps & 0xFF)); ms.WriteByte((byte)(lowCaps >> 8));
                ms.WriteByte(255);
                ms.Write(new byte[] { 2, 0 }, 0, 2);
                ushort hiCaps = 0x000A;
                ms.WriteByte((byte)(hiCaps & 0xFF)); ms.WriteByte((byte)(hiCaps >> 8));
                ms.WriteByte(21);
                ms.Write(new byte[10], 0, 10);
                ms.Write(nonce, 8, 12);
                ms.WriteByte(0x00);
                byte[] plug = Encoding.ASCII.GetBytes("caching_sha2_password\0");
                ms.Write(plug, 0, plug.Length);
                WritePkt(ns, ms.ToArray(), ref seq);
            }
            ReadPkt(ns, ref seq);
            WritePkt(ns, new byte[] { 0x01, 0x03 }, ref seq);
            WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);

            while (!_stop)
            {
                byte[] cmd;
                try { cmd = ReadPkt(ns, ref seq); }
                catch { break; }
                if (cmd.Length == 0 || cmd[0] == 0x01) break;
                if (cmd[0] != 0x03) continue;
                string sql = Encoding.UTF8.GetString(cmd, 1, cmd.Length - 1).Trim();
                bool isAfter = string.Equals(Phase, "after", StringComparison.OrdinalIgnoreCase);

                if (sql.StartsWith("SET ", StringComparison.OrdinalIgnoreCase))
                {
                    WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);
                }
                else if (sql.IndexOf("SHOW GLOBAL STATUS", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string[][] rows = isAfter ? new string[][] {
                        new string[] { "Uptime", "10600" },
                        new string[] { "Questions", "17000" },
                        new string[] { "Com_select", "12000" },
                        new string[] { "Com_insert", "2400" },
                        new string[] { "Com_update", "1500" },
                        new string[] { "Com_delete", "250" },
                        new string[] { "Com_commit", "4000" },
                        new string[] { "Com_rollback", "12" },
                        new string[] { "Slow_queries", "5" },
                        new string[] { "Innodb_rows_read", "85000" },
                        new string[] { "Innodb_rows_inserted", "2400" },
                        new string[] { "Innodb_rows_updated", "1500" },
                        new string[] { "Innodb_rows_deleted", "250" },
                        new string[] { "Innodb_row_lock_waits", "8" },
                        new string[] { "Innodb_row_lock_time", "240" },
                        new string[] { "Innodb_buffer_pool_read_requests", "500000" },
                        new string[] { "Innodb_buffer_pool_reads", "2500" },
                        new string[] { "Threads_running", "6" },
                        new string[] { "Max_used_connections", "45" }
                    } : new string[][] {
                        new string[] { "Uptime", "10000" },
                        new string[] { "Questions", "5000" },
                        new string[] { "Com_select", "4000" },
                        new string[] { "Com_insert", "400" },
                        new string[] { "Com_update", "300" },
                        new string[] { "Com_delete", "50" },
                        new string[] { "Com_commit", "700" },
                        new string[] { "Com_rollback", "2" },
                        new string[] { "Slow_queries", "0" },
                        new string[] { "Innodb_rows_read", "15000" },
                        new string[] { "Innodb_rows_inserted", "400" },
                        new string[] { "Innodb_rows_updated", "300" },
                        new string[] { "Innodb_rows_deleted", "50" },
                        new string[] { "Innodb_row_lock_waits", "0" },
                        new string[] { "Innodb_row_lock_time", "0" },
                        new string[] { "Innodb_buffer_pool_read_requests", "100000" },
                        new string[] { "Innodb_buffer_pool_reads", "500" },
                        new string[] { "Threads_running", "2" },
                        new string[] { "Max_used_connections", "10" }
                    };
                    SendResultSet(ns, new string[] { "Variable_name", "Value" }, rows, ref seq);
                }
                else if (sql.IndexOf("SHOW GLOBAL VARIABLES", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "Variable_name", "Value" }, new string[][] {
                        new string[] { "version", "8.4.7" },
                        new string[] { "aurora_version", "3.09.0" },
                        new string[] { "innodb_buffer_pool_size", "1073741824" },
                        new string[] { "max_connections", "500" },
                        new string[] { "character_set_server", "utf8mb4" }
                    }, ref seq);
                }
                else if (sql.IndexOf("information_schema.TABLES", StringComparison.OrdinalIgnoreCase) >= 0 &&
                         sql.IndexOf("DATA_LENGTH", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string[] cols = new string[] { "TABLE_NAME", "ENGINE", "ROW_FORMAT", "TABLE_ROWS", "AVG_ROW_LENGTH", "DATA_LENGTH", "INDEX_LENGTH", "DATA_FREE", "AUTO_INCREMENT", "CREATE_TIME", "UPDATE_TIME", "TABLE_COLLATION", "TABLE_COMMENT", "CREATE_OPTIONS" };
                    string[][] rows = isAfter ? new string[][] {
                        new string[] { "config_settings", "InnoDB", "Dynamic", "4", "128", "16384", "0", "0", "5", "2026-01-01 00:00:00", "2026-11-24 15:10:00", "utf8mb4_0900_ai_ci", "", "" },
                        new string[] { "m_master", "InnoDB", "Dynamic", "3", "96", "16384", "0", "0", "4", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "マスタ", "" },
                        new string[] { "new_audit", "InnoDB", "Dynamic", "4", "128", "16384", "0", "0", "5", "2026-11-24 15:00:00", "2026-11-24 15:10:00", "utf8mb4_0900_ai_ci", "", "" },
                        new string[] { "orders", "InnoDB", "Dynamic", "13", "256", "49152", "32768", "4096", "18", "2026-01-01 00:00:00", "2026-11-24 15:10:00", "utf8mb4_0900_ai_ci", "注文", "stats_auto_recalc=0" },
                        new string[] { "users", "InnoDB", "Dynamic", "5", "180", "16384", "16384", "0", "6", "2026-01-01 00:00:00", "2026-11-24 15:10:00", "utf8mb4_0900_ai_ci", "会員", "" }
                    } : new string[][] {
                        new string[] { "config_settings", "InnoDB", "Dynamic", "4", "128", "16384", "0", "0", "5", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "", "" },
                        new string[] { "m_master", "InnoDB", "Dynamic", "3", "96", "16384", "0", "0", "4", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "マスタ", "" },
                        new string[] { "orders", "InnoDB", "Dynamic", "10", "240", "16384", "16384", "0", "11", "2026-01-01 00:00:00", "2026-11-24 11:00:00", "utf8mb4_0900_ai_ci", "注文", "stats_auto_recalc=0" },
                        new string[] { "temp_work", "InnoDB", "Dynamic", "2", "64", "16384", "0", "0", "3", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "", "" },
                        new string[] { "users", "InnoDB", "Dynamic", "5", "180", "16384", "0", "0", "6", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "会員", "" }
                    };
                    SendResultSet(ns, cols, rows, ref seq);
                }
                else if (sql.IndexOf("information_schema.COLUMNS", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string[] cols = new string[] { "TABLE_NAME", "COLUMN_NAME", "ORDINAL_POSITION", "COLUMN_TYPE", "IS_NULLABLE", "COLUMN_KEY", "COLUMN_DEFAULT", "EXTRA", "CHARACTER_SET_NAME", "COLLATION_NAME", "COLUMN_COMMENT" };
                    List<string[]> rows = new List<string[]>();
                    rows.Add(new string[] { "config_settings", "id", "1", "bigint", "NO", "PRI", null, "auto_increment", null, null, "" });
                    rows.Add(new string[] { "config_settings", "cfg_key", "2", "varchar(64)", "NO", "UNI", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "config_settings", "cfg_val", "3", "varchar(64)", "NO", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "config_settings", "note", "4", "varchar(64)", "YES", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "m_master", "id", "1", "int", "NO", "PRI", null, "auto_increment", null, null, "" });
                    rows.Add(new string[] { "m_master", "code", "2", "varchar(16)", "NO", "UNI", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "m_master", "label", "3", "varchar(64)", "NO", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "orders", "id", "1", "bigint", "NO", "PRI", null, "auto_increment", null, null, "" });
                    rows.Add(new string[] { "orders", "user_id", "2", "bigint", "NO", "MUL", null, "", null, null, "" });
                    rows.Add(new string[] { "orders", "status", "3", "varchar(20)", "NO", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "orders", "amount", "4", "int", "NO", "", null, "", null, null, "" });
                    rows.Add(new string[] { "orders", "created_at", "5", "datetime", "NO", "", null, "", null, null, "" });
                    rows.Add(new string[] { "users", "id", "1", "bigint", "NO", "PRI", null, "auto_increment", null, null, "" });
                    rows.Add(new string[] { "users", "plan", "2", "varchar(20)", "NO", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "users", "status", "3", isAfter ? "varchar(40)" : "varchar(20)", "NO", isAfter ? "MUL" : "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    rows.Add(new string[] { "users", "created_at", "4", "datetime", "NO", "", null, "", null, null, "" });
                    if (isAfter)
                    {
                        rows.Add(new string[] { "new_audit", "id", "1", "bigint", "NO", "PRI", null, "auto_increment", null, null, "" });
                        rows.Add(new string[] { "new_audit", "event", "2", "varchar(32)", "NO", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    }
                    else
                    {
                        rows.Add(new string[] { "temp_work", "id", "1", "bigint", "NO", "PRI", null, "auto_increment", null, null, "" });
                        rows.Add(new string[] { "temp_work", "tag", "2", "varchar(32)", "NO", "", null, "", "utf8mb4", "utf8mb4_0900_ai_ci", "" });
                    }
                    SendResultSet(ns, cols, rows.ToArray(), ref seq);
                }
                else if (sql.IndexOf("information_schema.STATISTICS", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string[] cols = new string[] { "TABLE_NAME", "INDEX_NAME", "NON_UNIQUE", "SEQ_IN_INDEX", "COLUMN_NAME", "CARDINALITY", "INDEX_TYPE" };
                    List<string[]> rows = new List<string[]>();
                    rows.Add(new string[] { "orders", "PRIMARY", "0", "1", "id", isAfter ? "13" : "10", "BTREE" });
                    rows.Add(new string[] { "orders", "idx_orders_user", "1", "1", "user_id", isAfter ? "6" : "5", "BTREE" });
                    rows.Add(new string[] { "users", "PRIMARY", "0", "1", "id", "5", "BTREE" });
                    if (isAfter) rows.Add(new string[] { "users", "idx_users_status", "1", "1", "status", "2", "BTREE" });
                    SendResultSet(ns, cols, rows.ToArray(), ref seq);
                }
                else if (sql.IndexOf("information_schema.KEY_COLUMN_USAGE", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "CONSTRAINT_NAME", "TABLE_NAME", "COLUMN_NAME", "REFERENCED_TABLE_NAME", "REFERENCED_COLUMN_NAME" }, new string[][] {
                        new string[] { "fk_orders_user", "orders", "user_id", "users", "id" }
                    }, ref seq);
                }
                else if (sql.IndexOf("SHOW FULL TABLES", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string[][] rows = isAfter ? new string[][] {
                        new string[] { "config_settings", "BASE TABLE" },
                        new string[] { "m_master", "BASE TABLE" },
                        new string[] { "new_audit", "BASE TABLE" },
                        new string[] { "orders", "BASE TABLE" },
                        new string[] { "users", "BASE TABLE" }
                    } : new string[][] {
                        new string[] { "config_settings", "BASE TABLE" },
                        new string[] { "m_master", "BASE TABLE" },
                        new string[] { "orders", "BASE TABLE" },
                        new string[] { "temp_work", "BASE TABLE" },
                        new string[] { "users", "BASE TABLE" }
                    };
                    SendResultSet(ns, new string[] { "Tables_in_richdb", "Table_type" }, rows, ref seq);
                }
                else if (sql.IndexOf("config_settings", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Stat-invariant hidden mutation on id=2: BBB2 -> BXY2 (same row count=4, same distinct=4, same len=4, same min=AAA1, same max=DDD4, same Top1!)
                    string[][] rows = isAfter ? new string[][] {
                        new string[] { "1", "K_01", "AAA1", "fixed" },
                        new string[] { "2", "K_02", "BXY2", "fixed" },
                        new string[] { "3", "K_03", "CCC3", "fixed" },
                        new string[] { "4", "K_04", "DDD4", "fixed" }
                    } : new string[][] {
                        new string[] { "1", "K_01", "AAA1", "fixed" },
                        new string[] { "2", "K_02", "BBB2", "fixed" },
                        new string[] { "3", "K_03", "CCC3", "fixed" },
                        new string[] { "4", "K_04", "DDD4", "fixed" }
                    };
                    SendResultSet(ns, new string[] { "id", "cfg_key", "cfg_val", "note" }, rows, ref seq);
                }
                else if (sql.IndexOf("m_master", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "id", "code", "label" }, new string[][] {
                        new string[] { "1", "M01", "東京" },
                        new string[] { "2", "M02", "大阪" },
                        new string[] { "3", "M03", "福岡" }
                    }, ref seq);
                }
                else if (sql.IndexOf("users", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    string[][] rows = isAfter ? new string[][] {
                        new string[] { "1", "STANDARD", "ACTIVE", "2026-01-01 09:00:00" },
                        new string[] { "2", "STANDARD", "ACTIVE", "2026-01-02 09:00:00" },
                        new string[] { "3", "PRO",      "ACTIVE", "2026-01-03 09:00:00" },
                        new string[] { "4", "PRO",      "ACTIVE", "2026-01-04 09:00:00" },
                        new string[] { "5", "STANDARD", "SUSPENDED", "2026-01-05 09:00:00" }
                    } : new string[][] {
                        new string[] { "1", "STANDARD", "ACTIVE", "2026-01-01 09:00:00" },
                        new string[] { "2", "STANDARD", "ACTIVE", "2026-01-02 09:00:00" },
                        new string[] { "3", "STANDARD", "ACTIVE", "2026-01-03 09:00:00" },
                        new string[] { "4", "PRO",      "ACTIVE", "2026-01-04 09:00:00" },
                        new string[] { "5", "STANDARD", "ACTIVE", "2026-01-05 09:00:00" }
                    };
                    SendResultSet(ns, new string[] { "id", "plan", "status", "created_at" }, rows, ref seq);
                }
                else if (sql.IndexOf("orders", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    List<string[]> rows = new List<string[]>();
                    if (!isAfter)
                    {
                        rows.Add(new string[] { "1", "1", "PAID",    "1000", "2026-11-24 10:00:00" });
                        rows.Add(new string[] { "2", "2", "PENDING", "2000", "2026-11-24 10:10:00" });
                        rows.Add(new string[] { "3", "3", "PAID",    "3000", "2026-11-24 10:20:00" });
                        rows.Add(new string[] { "4", "4", "PAID",    "4000", "2026-11-24 10:30:00" });
                        rows.Add(new string[] { "5", "5", "PAID",    "5000", "2026-11-24 10:40:00" });
                        rows.Add(new string[] { "6", "1", "PAID",    "6000", "2026-11-24 11:00:00" });
                        rows.Add(new string[] { "7", "2", "PAID",    "7000", "2026-11-24 11:10:00" });
                        rows.Add(new string[] { "8", "3", "PAID",    "8000", "2026-11-24 11:20:00" });
                        rows.Add(new string[] { "9", "4", "PAID",    "9000", "2026-11-24 11:30:00" });
                        rows.Add(new string[] { "10","5", "PAID",    "10000","2026-11-24 11:40:00" });
                    }
                    else
                    {
                        // id=1 DELETED; id=2 UPDATED (PENDING->PAID, 2000->2500); id=3..10 UNCHANGED; id=11..14 INSERTED (id=13 ERROR status, id=14 orphan user_id=999!)
                        rows.Add(new string[] { "2", "2", "PAID",    "2500", "2026-11-24 10:10:00" });
                        rows.Add(new string[] { "3", "3", "PAID",    "3000", "2026-11-24 10:20:00" });
                        rows.Add(new string[] { "4", "4", "PAID",    "4000", "2026-11-24 10:30:00" });
                        rows.Add(new string[] { "5", "5", "PAID",    "5000", "2026-11-24 10:40:00" });
                        rows.Add(new string[] { "6", "1", "PAID",    "6000", "2026-11-24 11:00:00" });
                        rows.Add(new string[] { "7", "2", "PAID",    "7000", "2026-11-24 11:10:00" });
                        rows.Add(new string[] { "8", "3", "PAID",    "8000", "2026-11-24 11:20:00" });
                        rows.Add(new string[] { "9", "4", "PAID",    "9000", "2026-11-24 11:30:00" });
                        rows.Add(new string[] { "10","5", "PAID",    "10000","2026-11-24 11:40:00" });
                        rows.Add(new string[] { "11","1", "PAID",    "1500", "2026-11-24 15:01:00" });
                        rows.Add(new string[] { "12","2", "PAID",    "1800", "2026-11-24 15:05:00" });
                        rows.Add(new string[] { "13","3", "ERROR",   "0",    "2026-11-24 15:10:00" });
                        rows.Add(new string[] { "14","999","PAID",   "2200", "2026-11-24 15:15:00" });
                    }
                    SendResultSet(ns, new string[] { "id", "user_id", "status", "amount", "created_at" }, rows.ToArray(), ref seq);
                }
                else if (sql.IndexOf("new_audit", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "id", "event" }, new string[][] {
                        new string[] { "1", "TEST_START" }, new string[] { "2", "LOAD_PEAK" },
                        new string[] { "3", "CHECKPOINT" }, new string[] { "4", "TEST_END" }
                    }, ref seq);
                }
                else if (sql.IndexOf("temp_work", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "id", "tag" }, new string[][] {
                        new string[] { "1", "PRE_1" }, new string[] { "2", "PRE_2" }
                    }, ref seq);
                }
                else
                {
                    SendResultSet(ns, new string[] { "k" }, new string[0][], ref seq);
                }
            }
        }

        private void SendResultSet(NetworkStream ns, string[] cols, string[][] rows, ref byte seq)
        {
            WritePkt(ns, new byte[] { (byte)cols.Length }, ref seq);
            for (int c = 0; c < cols.Length; c++)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    WriteLenStr(ms, "def"); WriteLenStr(ms, "richdb"); WriteLenStr(ms, "t"); WriteLenStr(ms, "t");
                    WriteLenStr(ms, cols[c]); WriteLenStr(ms, cols[c]);
                    ms.WriteByte(0x0C);
                    byte flagsLow = (c == 0 && cols[c] == "id") ? (byte)0x02 : (byte)0x00;
                    ms.Write(new byte[] { 0xFF, 0x00, 0xFF, 0x00, 0x00, 0x00, 0xFD, flagsLow, 0x00, 0x00, 0x00, 0x00 }, 0, 12);
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
            }
            WritePkt(ns, new byte[] { 0xFE, 0x00, 0x00, 0x02, 0x00 }, ref seq);
            foreach (string[] r in rows)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    foreach (string cell in r)
                    {
                        if (cell == null) ms.WriteByte(0xFB);
                        else WriteLenStr(ms, cell);
                    }
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
            }
            WritePkt(ns, new byte[] { 0xFE, 0x00, 0x00, 0x02, 0x00 }, ref seq);
        }

        private static void WriteLenStr(Stream s, string v)
        {
            byte[] b = Encoding.UTF8.GetBytes(v);
            s.WriteByte((byte)b.Length);
            s.Write(b, 0, b.Length);
        }
        private static byte[] ReadPkt(NetworkStream ns, ref byte seq)
        {
            byte[] hdr = new byte[4];
            int off = 0;
            while (off < 4) { int r = ns.Read(hdr, off, 4 - off); if (r <= 0) throw new EndOfStreamException(); off += r; }
            int len = hdr[0] | (hdr[1] << 8) | (hdr[2] << 16);
            seq = (byte)(hdr[3] + 1);
            byte[] body = new byte[len];
            off = 0;
            while (off < len) { int r = ns.Read(body, off, len - off); if (r <= 0) throw new EndOfStreamException(); off += r; }
            return body;
        }
        private static void WritePkt(NetworkStream ns, byte[] body, ref byte seq)
        {
            byte[] hdr = new byte[] { (byte)(body.Length & 0xFF), (byte)((body.Length >> 8) & 0xFF), (byte)((body.Length >> 16) & 0xFF), seq++ };
            ns.Write(hdr, 0, 4);
            ns.Write(body, 0, body.Length);
            ns.Flush();
        }
        public void Dispose()
        {
            _stop = true;
            try { _listener.Stop(); } catch { }
        }
    }
}
'@
    if (-not ([System.Management.Automation.PSTypeName]'AuroraTestMock.RichDirectDbMockServer').Type) {
        Add-Type -TypeDefinition $richMockCs -ReferencedAssemblies @('System', 'System.Core')
    }

    $richDir = Join-Path $workDir 'direct_before_after_nocsv'
    New-Item -ItemType Directory -Path $richDir -Force | Out-Null
    $richMock = New-Object AuroraTestMock.RichDirectDbMockServer
    try {
        $richCfg = @{
            ServerName = '127.0.0.1'; Port = $richMock.Port; Database = 'richdb'; UserName = 'tester'; Password = 'pw'
            UseSshTunnel = $false; SshHost = ''; SshPort = 22; SshUser = ''; SshKeyPath = ''; SshPassphrase = ''
            SslMode = 'Disabled'; SslCaCert = ''
        }
        $directBeforeCom = Join-Path $richDir 'Direct_Before_COM.xlsx'
        $directBeforeXml = Join-Path $richDir 'Direct_Before_XML.xlsx'
        $directAfterCom  = Join-Path $richDir 'Direct_After_COM.xlsx'
        $directAfterXml  = Join-Path $richDir 'Direct_After_XML.xlsx'

        $richMock.Phase = 'before'
        $null = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $richCfg -DbLabel 'Aurora_Perf_Direct' -ExcelOutputPath $directBeforeCom -Engine 'Com'
        $null = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $richCfg -DbLabel 'Aurora_Perf_Direct' -ExcelOutputPath $directBeforeXml -Engine 'OpenXml'
        Start-Sleep -Seconds 2
        $richMock.Phase = 'after'
        $null = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $richCfg -DbLabel 'Aurora_Perf_Direct' -ExcelOutputPath $directAfterCom -Engine 'Com'
        $null = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $richCfg -DbLabel 'Aurora_Perf_Direct' -ExcelOutputPath $directAfterXml -Engine 'OpenXml'

        $csvCountInRichDir = @(Get-ChildItem -LiteralPath $richDir -Filter '*.csv' -Recurse).Count
        Assert-True ($csvCountInRichDir -eq 0) "DirectAnalyze Before & After emitted ZERO CSV files ($csvCountInRichDir CSVs)"

        # Verify both COM and OpenXML default-mode DirectAnalyze reports keep exact 4 visible sheets AND embed customXml/item1.xml
        foreach ($rp in @(@{ Name = 'Direct Before COM'; Path = $directBeforeCom }, @{ Name = 'Direct Before XML'; Path = $directBeforeXml })) {
            $rz = [System.IO.Compression.ZipFile]::OpenRead($rp.Path)
            try {
                $rWb = New-Object System.Xml.XmlDocument
                $rSr = New-Object System.IO.StreamReader($rz.GetEntry('xl/workbook.xml').Open()); $rWb.LoadXml($rSr.ReadToEnd()); $rSr.Dispose()
                $rNsm = New-Object System.Xml.XmlNamespaceManager (New-Object System.Xml.NameTable); $rNsm.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
                $rSheets = @($rWb.SelectNodes('//x:sheets/x:sheet', $rNsm) | ForEach-Object { $_.GetAttribute('name') })
                $indexRows = @(Get-IndexSheetRows $rp.Path)
                $orderPk = $indexRows | Where-Object { $_.A -ceq 'orders' -and $_.C -ceq 'PRIMARY' }
                $noIndex = $indexRows | Where-Object { $_.A -ceq 'temp_work' }
                Assert-True ($orderPk.D -ceq '`id`' -and $orderPk.I -eq 'OFF（テーブル指定）' -and $noIndex.B -eq 'なし' -and $noIndex.I -eq 'サーバー既定（値未取得）') "[$($rp.Name)] Visible cells show DB index definitions and table statistics settings"
                $hasCustomXml = (@($rz.Entries | Where-Object { $_.FullName -like 'customXml/item*.xml' -and $_.FullName -notlike '*itemProps*' }).Count -ge 1)
                Assert-True ($rSheets.Count -eq 4 -and $hasCustomXml) "[$($rp.Name)] Keeps exact 4 visible sheets while embedding lossless CustomXML snapshot"
            }
            finally { $rz.Dispose() }
        }

        # Verify real Microsoft Excel COM opens OpenXML-generated CustomXML workbook cleanly without corruption/repair
        $xlOpenTest = $null; $wbOpenTest = $null; $xlOpenPid = 0
        try {
            $xlOpenTest = New-Object -ComObject Excel.Application
            try { $xlOpenPid = [AuroraAnalyzer.ComHelper]::GetWindowProcessId([int]$xlOpenTest.Hwnd) } catch { $xlOpenPid = 0 }
            $xlOpenTest.Visible = $false; $xlOpenTest.DisplayAlerts = $false
            $wbOpenTest = $xlOpenTest.Workbooks.Open($directBeforeXml, 0, $true)
            $openedSheets = $wbOpenTest.Worksheets.Count
            $openedXmlParts = $wbOpenTest.CustomXMLParts.Count
            Assert-True ($openedSheets -eq 4 -and $openedXmlParts -ge 1) "Real Excel COM opens OpenXML DirectAnalyze workbook cleanly (Sheets=$openedSheets, CustomXMLParts=$openedXmlParts)"
            $wbOpenTest.Close($false)
            $xlOpenTest.Quit()
        }
        finally {
            if ($null -ne $wbOpenTest) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wbOpenTest) } catch {} }
            if ($null -ne $xlOpenTest) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xlOpenTest) } catch {} }
            [GC]::Collect(); [GC]::WaitForPendingFinalizers()
            if ($xlOpenPid -gt 0) { try { $p = [Diagnostics.Process]::GetProcessById($xlOpenPid); if (-not $p.HasExited -and -not $p.WaitForExit(1000)) { $p.Kill() } } catch {} }
        }

        # Verify cross-engine identity on DirectDB Before COM vs OpenXML (0 false positives!)
        $directIdentity = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($directBeforeCom, $directBeforeXml)
        Assert-True ($directIdentity.UsedFullSnapshot -and $directIdentity.TotalUniqueTableCount -eq 5 -and $directIdentity.UnchangedTableCount -eq 5 -and $directIdentity.ChangedTableCount -eq 0 -and $directIdentity.ChangedColumnTotal -eq 0) "DirectDB Before COM vs OpenXML yields 0 false positives (5/5 tables & all columns unchanged)"

        # Verify rich DirectDB Before vs After comparison (default 4-sheet reports, ZERO CSV!)
        $directCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($directBeforeCom, $directAfterCom)
        Assert-True ($directCmp.UsedFullSnapshot -and $directCmp.BeforeIsDirectDb -and $directCmp.AfterIsDirectDb -and $directCmp.BeforeSourceMode -eq 'DB直接' -and $directCmp.AfterSourceMode -eq 'DB直接') "DirectDB Before vs After uses full embedded CustomXML snapshot & DirectDB provenance"
        Assert-True ($directCmp.HasElapsedTime -and $directCmp.HasDbPhysicalMeta -and $directCmp.HasDbServerStatus -and $directCmp.HasAnyRowChurn) "DirectDB comparison computes elapsed velocity, physical DB metadata, server status deltas, and PK row churn"

        $dMaster = $directCmp.AllTables | Where-Object { $_.TableName -eq 'm_master' }
        $dCfg    = $directCmp.AllTables | Where-Object { $_.TableName -eq 'config_settings' }
        $dUsers  = $directCmp.AllTables | Where-Object { $_.TableName -eq 'users' }
        $dOrders = $directCmp.AllTables | Where-Object { $_.TableName -eq 'orders' }
        $dNew    = $directCmp.AllTables | Where-Object { $_.TableName -eq 'new_audit' }
        $dDel    = $directCmp.AllTables | Where-Object { $_.TableName -eq 'temp_work' }

        Assert-True ($dMaster.PrimaryStatus -eq '変更なし' -and $dMaster.ContentHashStatus -eq '一致' -and $dMaster.ChangedColumnCount -eq 0 -and $dMaster.UnchangedColumnCount -eq 3) "m_master verified as unchanged via exact 256-bit ContentHash (0 changed / 3 unchanged cols)"
        Assert-True ($dCfg.PrimaryStatus -eq '更新（データ更新）' -and $dCfg.ContentHashStatus -eq '変化' -and $dCfg.HasRowChurn -and $dCfg.RowChurnExact -and $dCfg.UpdatedRows -eq 1 -and $dCfg.UnchangedRows -eq 3 -and $dCfg.InsertedRows -eq 0 -and $dCfg.DeletedRows -eq 0) "config_settings stat-invariant hidden mutation caught by ContentHash & PK RowChurn (Updated=1, Unchanged=3)"
        $cfgValCol = $directCmp.AllColumnComparisons | Where-Object { $_.TableName -eq 'config_settings' -and $_.ColumnName -eq 'cfg_val' }
        $cfgKeyCol = $directCmp.AllColumnComparisons | Where-Object { $_.TableName -eq 'config_settings' -and $_.ColumnName -eq 'cfg_key' }
        Assert-True ($cfgValCol.IsChanged -and $cfgValCol.ContentHashStatus -eq '変化' -and (-not $cfgKeyCol.IsChanged) -and $cfgKeyCol.ContentHashStatus -eq '一致') "AllColumnComparisons pinpoints hidden changed column (cfg_val) while confirming unchanged sibling columns (cfg_key)"

        Assert-True ($dOrders.PrimaryStatus -eq '追加・更新' -and $dOrders.RowDelta -eq 3 -and $dOrders.HasRowChurn -and $dOrders.RowChurnExact -and $dOrders.InsertedRows -eq 4 -and $dOrders.UpdatedRows -eq 1 -and $dOrders.DeletedRows -eq 1 -and $dOrders.UnchangedRows -eq 8) "orders exact PK RowChurn detects simultaneous +4 inserts, 1 update, -1 delete, 8 unchanged (net +3)"
        Assert-True ($dOrders.HasAutoIncrement -and $dOrders.AutoIncrementDelta -eq 7 -and $dOrders.AutoIncrementGap -eq 4 -and $dOrders.DataLengthDeltaKB -gt 0 -and $dOrders.IndexLengthDeltaKB -gt 0 -and $dOrders.DataFreeDeltaKB -gt 0) "orders detects physical InnoDB Data/Index/DataFree growth and AUTO_INCREMENT rollback gap (+7 vs +3 = gap 4)"
        Assert-True (@($dOrders.ColumnDiffs | Where-Object { $_.Category -eq 'カテゴリ分布' -and $_.Severity -eq '警告' -and $_.MetricName -match 'ERROR' -and $_.DeltaSummary -match '異常系値新規出現' }).Count -ge 1) "orders detects newly appeared anomaly/error category value 'ERROR' with 警告 alert"

        Assert-True (@($directCmp.DbSchemaDiffs | Where-Object { $_.TableName -eq 'users' -and $_.ObjectType -eq 'カラムDDL' -and $_.ObjectName -eq 'status' }).Count -ge 1) "DbSchemaDiffs detects DDL type widening on users.status (varchar(20) -> varchar(40))"
        Assert-True (@($directCmp.DbSchemaDiffs | Where-Object { $_.TableName -eq 'users' -and $_.ObjectType -eq 'インデックス' -and $_.ObjectName -eq 'idx_users_status' -and $_.ChangeType -eq '追加' }).Count -ge 1) "DbSchemaDiffs detects newly added index idx_users_status"
        Assert-True ($directCmp.OrphanRowDelta -eq 1 -and @($directCmp.RelationshipComparisons | Where-Object { $_.RelationKey -eq 'users.id → orders.user_id' -and $_.OrphanDelta -eq 1 -and $_.HasAlert }).Count -eq 1) "RelationshipComparisons detects +1 new FK orphan row on users.id → orders.user_id"
        Assert-True (@($directCmp.TimeSeriesDeltas | Where-Object { $_.TableColumn -eq 'orders.created_at' -and $_.Granularity -eq '時間帯別' -and $_.PeriodLabel -eq '15:00台' -and $_.DeltaCount -eq 4 }).Count -eq 1) "TimeSeriesDeltas captures exact +4 orders spike in 15:00台 time bucket"
        Assert-True ($directCmp.ServerMetricComparisons.Count -ge 10 -and @($directCmp.ServerMetricComparisons | Where-Object { $_.MetricName -match 'Slow_queries' -and $_.DeltaValue -eq 5 -and $_.Severity -eq '警告' }).Count -eq 1 -and @($directCmp.ServerMetricComparisons | Where-Object { $_.MetricName -match 'Buffer Pool' }).Count -ge 1) "ServerMetricComparisons captures SHOW GLOBAL STATUS workload deltas, Slow_queries alert, and Buffer Pool hit ratio"
        Assert-True ($dNew.PrimaryStatus -eq '追加（新規テーブル）' -and $dDel.PrimaryStatus -eq '削除（テーブル消失）' -and ($directCmp.ChangedColumnTotal + $directCmp.UnchangedColumnTotal) -eq $directCmp.TotalUniqueColumnCount) "New/deleted tables and complete changed+unchanged column totals are accounted accurately"

        # Generate full 8-sheet comparison reports from DirectDB-Before & DirectDB-After via .bat (COM & OpenXML) + full WCAG/Design Audit
        $directDiffCom = Join-Path $richDir 'Direct_Diff_COM.xlsx'
        $directDiffXml = Join-Path $richDir 'Direct_Diff_XML.xlsx'
        $batDirectCmpCom = cmd.exe /c "`"$batPath`" -Mode CompareAnalysis -NoGui -BeforeAnalysisPath `"$directBeforeCom`" -AfterAnalysisPath `"$directAfterCom`" -OutputPath `"$directDiffCom`" -ExcelEngine Com" 2>&1
        Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $directDiffCom)) "Two-stage .bat CompareAnalysis on DirectDB reports (COM) succeeded"
        if ($LASTEXITCODE -ne 0) { Write-Host ($batDirectCmpCom -join "`n") -ForegroundColor Red }
        $batDirectCmpXml = cmd.exe /c "`"$batPath`" -Mode CompareAnalysis -NoGui -BeforeAnalysisPath `"$directBeforeXml`" -AfterAnalysisPath `"$directAfterXml`" -OutputPath `"$directDiffXml`" -ExcelEngine OpenXml" 2>&1
        Assert-True ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $directDiffXml)) "Two-stage .bat CompareAnalysis on DirectDB reports (OpenXML) succeeded"
        if ($LASTEXITCODE -ne 0) { Write-Host ($batDirectCmpXml -join "`n") -ForegroundColor Red }

        Test-WorkbookVisualAudit -Label 'DirectDB Compare COM (8-sheet rich)'     -XlsxPath $directDiffCom -IsAnalysisWorkbook $false -IsComWorkbook $true  -HasDetailedSheets $false
        Test-WorkbookVisualAudit -Label 'DirectDB Compare OpenXML (8-sheet rich)' -XlsxPath $directDiffXml -IsAnalysisWorkbook $false -IsComWorkbook $false -HasDetailedSheets $false

        # 10.4 Clock reversal & DB Restart/Failover detection (compare After -> Before reversed)
        $revCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($directAfterCom, $directBeforeCom)
        Assert-True ($revCmp.ClockReversed -and $revCmp.DbRestartDetected -and ($revCmp.Insights -join "`n") -match '分析日時の逆転' -and ($revCmp.Insights -join "`n") -match '再起動/フェイルオーバー') "Swapped Before/After triggers ClockReversed and DbRestartDetected alerts accurately"
    }
    finally { $richMock.Dispose() }

    # 10.2 Legacy .xlsx (NO customXml part) fallback & mixed legacy-vs-new 0-false-positive verification
    function Copy-WithoutCustomXml([string]$Src, [string]$Dst) {
        $srcZip = [System.IO.Compression.ZipFile]::OpenRead($Src)
        $dstZip = [System.IO.Compression.ZipFile]::Open($Dst, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($e in $srcZip.Entries) {
                if ($e.FullName -like 'customXml/*') { continue }
                $ne = $dstZip.CreateEntry($e.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
                $inS = $e.Open(); $outS = $ne.Open()
                try { $inS.CopyTo($outS) } finally { $inS.Dispose(); $outS.Dispose() }
            }
        }
        finally { $srcZip.Dispose(); $dstZip.Dispose() }
    }
    $legacyBefore = Join-Path $workDir 'Legacy_Before_NoCustomXml.xlsx'
    $legacyAfter  = Join-Path $workDir 'Legacy_After_NoCustomXml.xlsx'
    Copy-WithoutCustomXml $beforeXmlXlsx $legacyBefore
    Copy-WithoutCustomXml $afterXmlXlsx  $legacyAfter
    $legSnap = [AuroraAnalyzer.AnalysisComparisonEngine]::LoadAnalysisWorkbook($legacyBefore)
    $legVsNewSame = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($legacyBefore, $beforeXmlXlsx)
    $legVsLegDiff = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($legacyBefore, $legacyAfter)
    Assert-True (-not $legSnap.HasEmbeddedSnapshot) "Legacy workbook without customXml cleanly falls back to visible-sheet parsing"
    Assert-True ($legVsNewSame.TotalUniqueTableCount -eq 7 -and $legVsNewSame.UnchangedTableCount -eq 7 -and $legVsNewSame.ChangedTableCount -eq 0) "Mixed Legacy (no customXml) vs New (with customXml) identical dataset yields 0 false positives (7/7 unchanged)"
    Assert-True ($legVsLegDiff.TotalUniqueTableCount -eq 8 -and $legVsLegDiff.UnchangedTables.Count -eq 2 -and $legVsLegDiff.AddedTables.Count -eq 3 -and $legVsLegDiff.UpdatedTables.Count -eq 3 -and $legVsLegDiff.DeletedTables.Count -eq 1) "Legacy-vs-Legacy comparison preserves full 8-table bucket accuracy (Unchanged=2, Added=3, Updated=3, Deleted=1)"

    # 10.3 Large-table Bottom-K coordinated sampling (> 2,048 rows) row churn estimation end-to-end through CustomXML
    $bigDirB = Join-Path $workDir 'big_sketch_before'
    $bigDirA = Join-Path $workDir 'big_sketch_after'
    New-Item -ItemType Directory -Path $bigDirB, $bigDirA -Force | Out-Null
    $bigLinesB = New-Object System.Collections.Generic.List[string]
    $bigLinesB.Add('id,payload')
    for ($i = 1; $i -le 3000; $i++) { $bigLinesB.Add("$i,val_$i") }
    [System.IO.File]::WriteAllLines((Join-Path $bigDirB 'big_events.csv'), $bigLinesB, (New-Object System.Text.UTF8Encoding($false)))

    $bigLinesA = New-Object System.Collections.Generic.List[string]
    $bigLinesA.Add('id,payload')
    for ($i = 51; $i -le 3200; $i++) {
        $v = if ($i -le 150) { "mod_$i" } else { "val_$i" }
        $bigLinesA.Add("$i,$v")
    }
    [System.IO.File]::WriteAllLines((Join-Path $bigDirA 'big_events.csv'), $bigLinesA, (New-Object System.Text.UTF8Encoding($false)))

    $bigXlsxB = Join-Path $workDir 'big_before.xlsx'
    $bigXlsxA = Join-Path $workDir 'big_after.xlsx'
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $bigDirB -ExcelOutputPath $bigXlsxB -Engine 'OpenXml'
    $null = Invoke-AnalyzerPipeline -RunMode 'AnalyzeOnly' -CsvFolder $bigDirA -ExcelOutputPath $bigXlsxA -Engine 'OpenXml'
    $bigCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($bigXlsxB, $bigXlsxA)
    $bigT = $bigCmp.AllTables[0]
    Assert-True ($bigT.HasRowChurn -and (-not $bigT.RowChurnExact) -and $bigT.RowDelta -eq 150 -and ($bigT.InsertedRows - $bigT.DeletedRows) -eq 150 -and $bigT.UpdatedRows -ge 65 -and $bigT.UpdatedRows -le 135 -and $bigT.DeletedRows -ge 20 -and $bigT.DeletedRows -le 80 -and $bigT.InsertedRows -ge 155 -and $bigT.InsertedRows -le 245) "Bottom-K coordinated sketch (>2,048 rows) end-to-end accurately estimates churn (+$($bigT.InsertedRows) / upd $($bigT.UpdatedRows) / -$($bigT.DeletedRows) / unc $($bigT.UnchangedRows); exact net delta=+150)"

    # 10.5 Deep Index & InnoDB Statistics Settings Verification (ordering, composite functional index, MyISAM, quotes/commas, COM/OpenXML Burgundy styling, ExportAndAnalyze diff, legacy snapshot parity)
    $idxStatsMockCs = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;

namespace AuroraTestMock
{
    public class IndexStatsDiffMockServer : IDisposable
    {
        private TcpListener _listener;
        private Thread _thread;
        private volatile bool _stop;
        public int Port { get; private set; }
        public string Phase { get; set; }

        public IndexStatsDiffMockServer()
        {
            Phase = "before";
            _listener = new TcpListener(IPAddress.Loopback, 0);
            _listener.Start();
            Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
            _thread = new Thread(RunLoop);
            _thread.IsBackground = true;
            _thread.Start();
        }

        private void RunLoop()
        {
            while (!_stop)
            {
                try
                {
                    if (!_listener.Pending()) { Thread.Sleep(15); continue; }
                    using (TcpClient client = _listener.AcceptTcpClient())
                    {
                        try { HandleClient(client); }
                        catch (IOException) { }
                        catch (SocketException) { }
                    }
                }
                catch { break; }
            }
        }

        private void HandleClient(TcpClient client)
        {
            NetworkStream ns = client.GetStream();
            byte seq = 0;
            byte[] nonce = Encoding.ASCII.GetBytes("12345678901234567890");
            using (MemoryStream ms = new MemoryStream())
            {
                ms.WriteByte(0x0A);
                byte[] ver = Encoding.ASCII.GetBytes("8.4.7-aurora-idx\0");
                ms.Write(ver, 0, ver.Length);
                ms.Write(new byte[] { 1, 0, 0, 0 }, 0, 4);
                ms.Write(nonce, 0, 8);
                ms.WriteByte(0x00);
                ushort lowCaps = 0xA20D;
                ms.WriteByte((byte)(lowCaps & 0xFF)); ms.WriteByte((byte)(lowCaps >> 8));
                ms.WriteByte(255);
                ms.Write(new byte[] { 2, 0 }, 0, 2);
                ushort hiCaps = 0x000A;
                ms.WriteByte((byte)(hiCaps & 0xFF)); ms.WriteByte((byte)(hiCaps >> 8));
                ms.WriteByte(21);
                ms.Write(new byte[10], 0, 10);
                ms.Write(nonce, 8, 12);
                ms.WriteByte(0x00);
                byte[] plug = Encoding.ASCII.GetBytes("caching_sha2_password\0");
                ms.Write(plug, 0, plug.Length);
                WritePkt(ns, ms.ToArray(), ref seq);
            }
            ReadPkt(ns, ref seq);
            WritePkt(ns, new byte[] { 0x01, 0x03 }, ref seq);
            WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);

            while (!_stop)
            {
                byte[] cmd;
                try { cmd = ReadPkt(ns, ref seq); }
                catch { break; }
                if (cmd.Length == 0 || cmd[0] == 0x01) break;
                if (cmd[0] != 0x03) continue;
                string sql = Encoding.UTF8.GetString(cmd, 1, cmd.Length - 1).Trim();
                bool isAfter = string.Equals(Phase, "after", StringComparison.OrdinalIgnoreCase);

                if (sql.StartsWith("SET ", StringComparison.OrdinalIgnoreCase))
                {
                    WritePkt(ns, new byte[] { 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00 }, ref seq);
                }
                else if (sql.IndexOf("SHOW GLOBAL STATUS", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "Variable_name", "Value" }, new string[][] {
                        new string[] { "Uptime", isAfter ? "2000" : "1000" }
                    }, ref seq);
                }
                else if (sql.IndexOf("SHOW GLOBAL VARIABLES", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "Variable_name", "Value" }, new string[][] {
                        new string[] { "innodb_stats_persistent", "on" },
                        new string[] { "innodb_stats_auto_recalc", "off" },
                        new string[] { "innodb_stats_persistent_sample_pages", "24" },
                        new string[] { "innodb_stats_transient_sample_pages", isAfter ? "16" : "12" }
                    }, ref seq);
                }
                else if (sql.IndexOf("SHOW FULL TABLES", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "Tables_in_idxdb", "Table_type" }, new string[][] {
                        new string[] { "t_archive", "BASE TABLE" },
                        new string[] { "t_excluded", "BASE TABLE" },
                        new string[] { "t_orders", "BASE TABLE" }
                    }, ref seq);
                }
                else if (sql.IndexOf("information_schema.TABLES", StringComparison.OrdinalIgnoreCase) >= 0 &&
                         sql.IndexOf("CREATE_OPTIONS", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    bool fullMeta = sql.IndexOf("DATA_LENGTH", StringComparison.OrdinalIgnoreCase) >= 0;
                    string orderOpts = isAfter
                        ? "stats_persistent=1 stats_auto_recalc=1 stats_sample_pages=50"
                        : "DATA DIRECTORY='/tmp/stats_persistent=0' stats_persistent=1, STATS_AUTO_RECALC=0 stats_sample_pages=0";
                    string archiveEng = isAfter ? "InnoDB" : "MyISAM";
                    if (fullMeta)
                    {
                        string[] cols = new string[] { "TABLE_NAME", "ENGINE", "CREATE_OPTIONS", "ROW_FORMAT", "TABLE_ROWS", "AVG_ROW_LENGTH", "DATA_LENGTH", "INDEX_LENGTH", "DATA_FREE", "AUTO_INCREMENT", "CREATE_TIME", "UPDATE_TIME", "TABLE_COLLATION", "TABLE_COMMENT" };
                        SendResultSet(ns, cols, new string[][] {
                            new string[] { "t_archive", archiveEng, "", "Dynamic", "2", "64", "16384", "0", "0", "3", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "" },
                            new string[] { "t_excluded", "InnoDB", "", "Dynamic", "1", "64", "16384", "0", "0", "2", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "" },
                            new string[] { "t_orders", "InnoDB", orderOpts, "Dynamic", "3", "128", "16384", "16384", "0", "4", "2026-01-01 00:00:00", "2026-01-01 00:00:00", "utf8mb4_0900_ai_ci", "" }
                        }, ref seq);
                    }
                    else
                    {
                        SendResultSet(ns, new string[] { "TABLE_NAME", "ENGINE", "CREATE_OPTIONS" }, new string[][] {
                            new string[] { "t_archive", archiveEng, "" },
                            new string[] { "t_excluded", "InnoDB", "" },
                            new string[] { "t_orders", "InnoDB", orderOpts }
                        }, ref seq);
                    }
                }
                else if (sql.IndexOf("information_schema.tables", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "TABLE_NAME", "TABLE_ROWS" }, new string[][] {
                        new string[] { "t_archive", "2" },
                        new string[] { "t_excluded", "1" },
                        new string[] { "t_orders", "3" }
                    }, ref seq);
                }
                else if (sql.IndexOf("information_schema.STATISTICS", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Intentionally emit idx_mixed parts out of SEQ_IN_INDEX order (2 then 1) and non-PRIMARY before PRIMARY
                    string[] cols = new string[] { "TABLE_NAME", "INDEX_NAME", "NON_UNIQUE", "SEQ_IN_INDEX", "COLUMN_NAME", "CARDINALITY", "INDEX_TYPE", "EXPRESSION", "SUB_PART", "COLLATION", "IS_VISIBLE" };
                    SendResultSet(ns, cols, new string[][] {
                        new string[] { "t_excluded", "PRIMARY", "0", "1", "id", "1", "BTREE", null, null, "A", "YES" },
                        new string[] { "t_orders", "idx_mixed", "1", "2", null, "2", "BTREE", isAfter ? "upper(`plan`)" : "lower(`plan`)", null, "A", "YES" },
                        new string[] { "t_orders", "idx_mixed", "1", "1", "user_id", "3", "BTREE", null, isAfter ? "16" : "12", "A", "YES" },
                        new string[] { "t_orders", "ux_code", "0", "1", "code", "3", "BTREE", null, null, isAfter ? "A" : "D", isAfter ? "NO" : "YES" },
                        new string[] { "t_orders", "PRIMARY", "0", "1", "id", "3", "BTREE", null, null, "A", "YES" }
                    }, ref seq);
                }
                else if (sql.IndexOf("t_orders", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "id", "user_id", "code", "plan" }, new string[][] {
                        new string[] { "1", "u001", "C01", "PRO" },
                        new string[] { "2", "u002", "C02", "STD" },
                        new string[] { "3", "u003", "C03", "FREE" }
                    }, ref seq);
                }
                else if (sql.IndexOf("t_archive", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    SendResultSet(ns, new string[] { "id", "note" }, new string[][] {
                        new string[] { "1", "old_1" },
                        new string[] { "2", "old_2" }
                    }, ref seq);
                }
                else
                {
                    SendResultSet(ns, new string[] { "k" }, new string[0][], ref seq);
                }
            }
        }

        private void SendResultSet(NetworkStream ns, string[] cols, string[][] rows, ref byte seq)
        {
            WritePkt(ns, new byte[] { (byte)cols.Length }, ref seq);
            for (int c = 0; c < cols.Length; c++)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    WriteLenStr(ms, "def"); WriteLenStr(ms, "idxdb"); WriteLenStr(ms, "t"); WriteLenStr(ms, "t");
                    WriteLenStr(ms, cols[c]); WriteLenStr(ms, cols[c]);
                    ms.WriteByte(0x0C);
                    byte flagsLow = (c == 0 && cols[c] == "id") ? (byte)0x02 : (byte)0x00;
                    ms.Write(new byte[] { 0xFF, 0x00, 0xFF, 0x00, 0x00, 0x00, 0xFD, flagsLow, 0x00, 0x00, 0x00, 0x00 }, 0, 12);
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
            }
            WritePkt(ns, new byte[] { 0xFE, 0x00, 0x00, 0x02, 0x00 }, ref seq);
            foreach (string[] r in rows)
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    foreach (string cell in r)
                    {
                        if (cell == null) ms.WriteByte(0xFB);
                        else WriteLenStr(ms, cell);
                    }
                    WritePkt(ns, ms.ToArray(), ref seq);
                }
            }
            WritePkt(ns, new byte[] { 0xFE, 0x00, 0x00, 0x02, 0x00 }, ref seq);
        }

        private static void WriteLenStr(Stream s, string v)
        {
            byte[] b = Encoding.UTF8.GetBytes(v);
            s.WriteByte((byte)b.Length);
            s.Write(b, 0, b.Length);
        }
        private static byte[] ReadPkt(NetworkStream ns, ref byte seq)
        {
            byte[] hdr = new byte[4];
            int off = 0;
            while (off < 4) { int r = ns.Read(hdr, off, 4 - off); if (r <= 0) throw new EndOfStreamException(); off += r; }
            int len = hdr[0] | (hdr[1] << 8) | (hdr[2] << 16);
            seq = (byte)(hdr[3] + 1);
            byte[] body = new byte[len];
            off = 0;
            while (off < len) { int r = ns.Read(body, off, len - off); if (r <= 0) throw new EndOfStreamException(); off += r; }
            return body;
        }
        private static void WritePkt(NetworkStream ns, byte[] body, ref byte seq)
        {
            byte[] hdr = new byte[] { (byte)(body.Length & 0xFF), (byte)((body.Length >> 8) & 0xFF), (byte)((body.Length >> 16) & 0xFF), seq++ };
            ns.Write(hdr, 0, 4);
            ns.Write(body, 0, body.Length);
            ns.Flush();
        }
        public void Dispose()
        {
            _stop = true;
            try { _listener.Stop(); } catch { }
        }
    }
}
'@
    if (-not ([System.Management.Automation.PSTypeName]'AuroraTestMock.IndexStatsDiffMockServer').Type) {
        Add-Type -TypeDefinition $idxStatsMockCs -ReferencedAssemblies @('System', 'System.Core')
    }

    function Get-IndexSheetStyledCells([string]$Path) {
        $zip = [IO.Compression.ZipFile]::OpenRead($Path)
        try {
            $nsm = New-Object System.Xml.XmlNamespaceManager (New-Object System.Xml.NameTable)
            $nsm.AddNamespace('x', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
            $wb = New-Object System.Xml.XmlDocument; $sr = [IO.StreamReader]::new($zip.GetEntry('xl/workbook.xml').Open()); $wb.LoadXml($sr.ReadToEnd()); $sr.Dispose()
            $rels = New-Object System.Xml.XmlDocument; $sr = [IO.StreamReader]::new($zip.GetEntry('xl/_rels/workbook.xml.rels').Open()); $rels.LoadXml($sr.ReadToEnd()); $sr.Dispose()
            $stDoc = New-Object System.Xml.XmlDocument; $sr = [IO.StreamReader]::new($zip.GetEntry('xl/styles.xml').Open()); $stDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
            $fonts = @($stDoc.SelectNodes('//x:fonts/x:font', $nsm) | ForEach-Object {
                $cn = $_.SelectSingleNode('x:color', $nsm)
                $rgb = if ($null -ne $cn -and $cn.HasAttribute('rgb')) { $cn.GetAttribute('rgb').ToUpperInvariant() } else { '' }
                if ($rgb.Length -eq 8) { $rgb = $rgb.Substring(2) }
                $rgb
            })
            $xfs = @($stDoc.SelectNodes('//x:cellXfs/x:xf', $nsm) | ForEach-Object {
                $fid = if ($_.HasAttribute('fontId')) { [int]$_.GetAttribute('fontId') } else { 0 }
                $al = $_.SelectSingleNode('x:alignment', $nsm)
                [PSCustomObject]@{ FontRgb = $fonts[$fid]; Horiz = if ($null -ne $al) { $al.GetAttribute('horizontal') } else { '' } }
            })
            $sst = @()
            if ($null -ne $zip.GetEntry('xl/sharedStrings.xml')) {
                $ssDoc = New-Object System.Xml.XmlDocument; $sr = [IO.StreamReader]::new($zip.GetEntry('xl/sharedStrings.xml').Open()); $ssDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
                $sst = @($ssDoc.SelectNodes('//x:si', $nsm) | ForEach-Object { $_.InnerText })
            }
            $sheet = $wb.SelectNodes('//x:sheets/x:sheet', $nsm) | Where-Object { $_.GetAttribute('name') -ceq '09_インデックス・統計設定' }
            $rid = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $target = ($rels.DocumentElement.ChildNodes | Where-Object { $_.GetAttribute('Id') -ceq $rid }).GetAttribute('Target')
            $part = [Uri]::new([Uri]'http://workbook/xl/workbook.xml', $target).AbsolutePath.TrimStart('/')
            $shDoc = New-Object System.Xml.XmlDocument; $sr = [IO.StreamReader]::new($zip.GetEntry($part).Open()); $shDoc.LoadXml($sr.ReadToEnd()); $sr.Dispose()
            $subCell = $shDoc.SelectSingleNode('//x:sheetData/x:row[@r="2"]/x:c[@r="A2"]', $nsm)
            $subtitle = if ($null -ne $subCell) { if ($subCell.GetAttribute('t') -eq 's') { $sst[[int]$subCell.SelectSingleNode('x:v', $nsm).InnerText] } else { $subCell.InnerText } } else { '' }
            $burgundyTexts = New-Object System.Collections.Generic.List[string]
            $centeredCols = New-Object System.Collections.Generic.HashSet[string]
            foreach ($row in $shDoc.SelectNodes('//x:sheetData/x:row', $nsm)) {
                if ([int]$row.GetAttribute('r') -lt 5) { continue }
                foreach ($c in $row.SelectNodes('x:c', $nsm)) {
                    $colL = $c.GetAttribute('r') -replace '\d+$', ''
                    $val = if ($c.GetAttribute('t') -eq 's') { $sst[[int]$c.SelectSingleNode('x:v', $nsm).InnerText] } else { $c.InnerText }
                    $sIdx = if ($c.HasAttribute('s')) { [int]$c.GetAttribute('s') } else { 0 }
                    if ($sIdx -ge 0 -and $sIdx -lt $xfs.Count) {
                        if ($xfs[$sIdx].FontRgb -eq '800020') { $burgundyTexts.Add("${colL}:${val}") }
                        if ($xfs[$sIdx].Horiz -eq 'center') { [void]$centeredCols.Add($colL) }
                    }
                }
            }
            return @{ Subtitle = $subtitle; Burgundy = $burgundyTexts.ToArray(); Centered = $centeredCols }
        }
        finally { $zip.Dispose() }
    }

    function Copy-WithOldSnapshotSchema([string]$Src, [string]$Dst) {
        $srcZip = [System.IO.Compression.ZipFile]::OpenRead($Src)
        $dstZip = [System.IO.Compression.ZipFile]::Open($Dst, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($e in $srcZip.Entries) {
                $ne = $dstZip.CreateEntry($e.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
                if ($e.FullName -like 'customXml/item*.xml' -and $e.FullName -notlike '*itemProps*') {
                    $sr = [IO.StreamReader]::new($e.Open()); $xmlText = $sr.ReadToEnd(); $sr.Dispose()
                    $xmlText = $xmlText -replace '\s+(indexesRead|tableName|statsPersistent|statsAutoRecalc|statsSamplePages|parts|visible)="[^"]*"', ''
                    $sw = [IO.StreamWriter]::new($ne.Open(), (New-Object System.Text.UTF8Encoding($false)))
                    try { $sw.Write($xmlText) } finally { $sw.Dispose() }
                }
                else {
                    $inS = $e.Open(); $outS = $ne.Open()
                    try { $inS.CopyTo($outS) } finally { $inS.Dispose(); $outS.Dispose() }
                }
            }
        }
        finally { $srcZip.Dispose(); $dstZip.Dispose() }
    }

    $idxDir = Join-Path $workDir 'idx_stats_verify'
    $idxCsvB = Join-Path $idxDir 'csv_before'
    $idxCsvA = Join-Path $idxDir 'csv_after'
    New-Item -ItemType Directory -Path $idxDir, $idxCsvB, $idxCsvA -Force | Out-Null
    $idxMock = New-Object AuroraTestMock.IndexStatsDiffMockServer
    try {
        $idxCfg = @{
            ServerName = '127.0.0.1'; Port = $idxMock.Port; Database = 'idxdb'; UserName = 'tester'; Password = 'pw'
            UseSshTunnel = $false; SshHost = ''; SshPort = 22; SshUser = ''; SshKeyPath = ''; SshPassphrase = ''
            SslMode = 'Disabled'; SslCaCert = ''
        }
        $idxDirectBeforeXml = Join-Path $idxDir 'Idx_Direct_Before_XML.xlsx'
        $idxDirectAfterCom  = Join-Path $idxDir 'Idx_Direct_After_COM.xlsx'
        $idxExpBeforeXml    = Join-Path $idxDir 'Idx_Export_Before_XML.xlsx'
        $idxExpAfterXml     = Join-Path $idxDir 'Idx_Export_After_XML.xlsx'

        $idxMock.Phase = 'before'
        $resDirBefore = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $idxCfg -DbLabel 'IdxVerifyDB' -ExcTables 't_excluded' -ExcelOutputPath $idxDirectBeforeXml -Engine 'OpenXml'
        $resExpBefore = Invoke-AnalyzerPipeline -RunMode 'ExportAndAnalyze' -ConnConfig $idxCfg -DbLabel 'IdxVerifyDB' -ExcTables 't_excluded' -CsvFolder $idxCsvB -ExcelOutputPath $idxExpBeforeXml -Engine 'OpenXml'

        $idxMock.Phase = 'after'
        $resDirAfter = Invoke-AnalyzerPipeline -RunMode 'DirectAnalyze' -ConnConfig $idxCfg -DbLabel 'IdxVerifyDB' -ExcTables 't_excluded' -ExcelOutputPath $idxDirectAfterCom -Engine 'Com'
        $resExpAfter = Invoke-AnalyzerPipeline -RunMode 'ExportAndAnalyze' -ConnConfig $idxCfg -DbLabel 'IdxVerifyDB' -ExcTables 't_excluded' -CsvFolder $idxCsvA -ExcelOutputPath $idxExpAfterXml -Engine 'OpenXml'

        # Verify target-table filtering, PRIMARY-first sorting, SEQ_IN_INDEX ordering, composite functional Columns integrity, MyISAM, STATS_SAMPLE_PAGES=0, lowercase normalization, and Summary insight
        $tOrdMeta = ($resDirBefore.Analysis.Tables | Where-Object { $_.TableName -eq 't_orders' }).DbMeta
        $mixedIdx = $tOrdMeta.Indexes | Where-Object { $_.IndexName -eq 'idx_mixed' }
        Assert-True ($resDirBefore.Analysis.TableCount -eq 2 -and @($resDirBefore.Analysis.Tables | Where-Object { $_.TableName -eq 't_excluded' }).Count -eq 0) "ExcludeTables keeps excluded table out of DirectAnalyze results"
        Assert-True ($mixedIdx.Columns -ceq 'user_id' -and $mixedIdx.KeyParts -ceq '`user_id`(12), (lower(`plan`))') "Composite column+expression index preserves SEQ_IN_INDEX order without dangling commas (Cols='$($mixedIdx.Columns)', Parts='$($mixedIdx.KeyParts)')"
        Assert-True (($resDirBefore.Analysis.AuroraInsights -join "`n") -match '【インデックス・InnoDB統計設定】.*09_インデックス・統計設定') "01_サマリー insights include DB index & InnoDB statistics summary"

        $beforeRows = @(Get-IndexSheetRows $idxDirectBeforeXml)
        $ordRows = @($beforeRows | Where-Object { $_.A -ceq 't_orders' })
        $arcRow = $beforeRows | Where-Object { $_.A -ceq 't_archive' }
        Assert-True ($beforeRows.Count -eq 4 -and $ordRows.Count -eq 3 -and $ordRows[0].C -ceq 'PRIMARY' -and $ordRows[1].C -ceq 'ux_code' -and $ordRows[2].C -ceq 'idx_mixed') "09_インデックス・統計設定 sorts indexes PRIMARY KEY -> UNIQUE -> INDEX per table"
        Assert-True ($ordRows[0].H -eq 'ON（テーブル指定）' -and $ordRows[0].I -eq 'OFF（テーブル指定）' -and $ordRows[0].J -eq '24（サーバー既定）' -and $ordRows[0].K -eq '12（サーバー既定）') "Quoted fake options ignored, comma-separated stats parsed, STATS_SAMPLE_PAGES=0 inherits server default, lowercase on/off normalized"
        Assert-True ($arcRow.B -eq 'なし' -and $arcRow.G -eq 'MyISAM' -and $arcRow.H -eq '対象外' -and $arcRow.I -eq '対象外' -and $arcRow.J -eq '対象外' -and $arcRow.K -eq '対象外') "Non-InnoDB (MyISAM) table displays 対象外 for all four InnoDB statistics columns"

        # Verify visual styling parity (Subtitle metadata, CenterCols, Burgundy highlights on なし / 不可視 / OFF（テーブル指定）) for BOTH OpenXML and COM
        $styBeforeXml = Get-IndexSheetStyledCells $idxDirectBeforeXml
        $styAfterCom  = Get-IndexSheetStyledCells $idxDirectAfterCom
        Assert-True ($styBeforeXml.Subtitle -match '分析日時:' -and $styBeforeXml.Subtitle -match '接続時点のDB定義' -and $styBeforeXml.Centered.Contains('B') -and $styBeforeXml.Centered.Contains('F') -and ($styBeforeXml.Burgundy -contains 'B:なし') -and ($styBeforeXml.Burgundy -contains 'I:OFF（テーブル指定）')) "OpenXML 09_インデックス・統計設定 has metadata subtitle, centered status columns, and Burgundy highlights on なし & OFF（テーブル指定）"
        Assert-True ($styAfterCom.Subtitle -match '分析日時:' -and $styAfterCom.Subtitle -match '接続時点のDB定義' -and $styAfterCom.Centered.Contains('B') -and $styAfterCom.Centered.Contains('F') -and ($styAfterCom.Burgundy -contains 'F:不可視')) "Excel COM 09_インデックス・統計設定 has metadata subtitle, centered status columns, and Burgundy highlight on 不可視"
        Test-WorkbookVisualAudit -Label 'Index/Stats Direct COM (After)'    -XlsxPath $idxDirectAfterCom  -IsAnalysisWorkbook $true -IsComWorkbook $true  -HasDetailedSheets $false
        Test-WorkbookVisualAudit -Label 'Index/Stats Direct OpenXML (Before)' -XlsxPath $idxDirectBeforeXml -IsAnalysisWorkbook $true -IsComWorkbook $false -HasDetailedSheets $false

        # Verify ExportAndAnalyze Before vs After detects visibility, functional expression, prefix, DESC, table stats, engine, and server stats diffs (even when HasMetadata=false!)
        $expDiff = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($idxExpBeforeXml, $idxExpAfterXml)
        Assert-True (@($expDiff.DbSchemaDiffs | Where-Object { $_.TableName -eq 't_orders' -and $_.ObjectType -eq 'インデックス' -and $_.ObjectName -eq 'ux_code' -and $_.Note -match '不可視化' -and $_.Note -match 'キー構成' }).Count -eq 1) "ExportAndAnalyze comparison detects index INVISIBLE toggle and DESC->ASC change on ux_code"
        Assert-True (@($expDiff.DbSchemaDiffs | Where-Object { $_.TableName -eq 't_orders' -and $_.ObjectType -eq 'インデックス' -and $_.ObjectName -eq 'idx_mixed' -and $_.BeforeDef -match 'lower' -and $_.AfterDef -match 'upper' }).Count -eq 1) "ExportAndAnalyze comparison detects functional expression & prefix length change on idx_mixed"
        Assert-True (@($expDiff.DbSchemaDiffs | Where-Object { $_.TableName -eq 't_orders' -and $_.ObjectType -eq '統計設定' -and $_.ObjectName -match 'STATS_AUTO_RECALC' }).Count -eq 1 -and @($expDiff.DbSchemaDiffs | Where-Object { $_.TableName -eq 't_orders' -and $_.ObjectType -eq '統計設定' -and $_.ObjectName -match 'STATS_SAMPLE_PAGES' }).Count -eq 1) "ExportAndAnalyze comparison detects table-level InnoDB STATS_AUTO_RECALC and STATS_SAMPLE_PAGES changes"
        Assert-True (@($expDiff.DbSchemaDiffs | Where-Object { $_.TableName -eq 't_archive' -and $_.ObjectType -eq 'テーブル設定' -and $_.BeforeDef -eq 'MyISAM' -and $_.AfterDef -eq 'InnoDB' }).Count -eq 1) "ExportAndAnalyze comparison detects storage engine change (MyISAM -> InnoDB)"
        Assert-True (@($expDiff.DbSchemaDiffs | Where-Object { $_.TableName -eq '(サーバー既定)' -and $_.ObjectType -eq '統計設定' -and $_.ObjectName -match 'innodb_stats_transient_sample_pages' -and $_.BeforeDef -eq '12' -and $_.AfterDef -eq '16' }).Count -eq 1) "Comparison detects global server innodb_stats_transient_sample_pages change (12 -> 16)"

        # Verify 0 false positives: DirectAnalyze Before vs ExportAndAnalyze Before, and Old-Schema CustomXML vs New-Schema CustomXML
        $crossIdxSame = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($idxDirectBeforeXml, $idxExpBeforeXml)
        Assert-True ($crossIdxSame.TotalUniqueTableCount -eq 2 -and $crossIdxSame.UnchangedTableCount -eq 2 -and $crossIdxSame.ChangedTableCount -eq 0 -and $crossIdxSame.DbSchemaDiffs.Count -eq 0) "DirectAnalyze vs ExportAndAnalyze identical DB state yields 0 false positives (0 schema/stats diffs)"

        $oldSchemaXml = Join-Path $idxDir 'Idx_OldSchema_Before.xlsx'
        Copy-WithOldSnapshotSchema $idxDirectBeforeXml $oldSchemaXml
        $oldVsNewCmp = [AuroraAnalyzer.AnalysisComparisonEngine]::CompareAnalysisWorkbooks($oldSchemaXml, $idxDirectBeforeXml)
        Assert-True ($oldVsNewCmp.TotalUniqueTableCount -eq 2 -and $oldVsNewCmp.UnchangedTableCount -eq 2 -and $oldVsNewCmp.ChangedTableCount -eq 0 -and $oldVsNewCmp.DbSchemaDiffs.Count -eq 0) "Older CustomXML snapshot (without parts/visible/stats* attrs) vs New snapshot yields 0 false positives"
    }
    finally { $idxMock.Dispose() }

    Write-Host "`n============================================================" -ForegroundColor Cyan
    Write-Host "VERIFICATION SUMMARY: PASS = $passCount, FAIL = $failCount" -ForegroundColor $(if ($failCount -eq 0) { 'Green' } else { 'Red' })
    Write-Host "============================================================" -ForegroundColor Cyan

    if ($failCount -gt 0) { exit 1 }
}
finally {
    if (-not $PortableOnly -and (Test-Path -LiteralPath $testRegRoot)) { Remove-Item -LiteralPath $testRegRoot -Recurse -Force -ErrorAction SilentlyContinue }
    if (Test-Path -LiteralPath $workDir) { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue }
}
