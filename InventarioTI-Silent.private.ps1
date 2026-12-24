#requires -Version 5.1
# Inventário TI Tecnoplanta - execução silenciosa em arquivo único (gerado por scripts\Build-InventarioSilent.ps1).
# Não edite este arquivo; altere os módulos em src\ e gere novamente.
[CmdletBinding()]
param(
    [switch]$DryRun,
    [switch]$Apply,
    [ValidateSet('Producao','Homologacao')][string]$Environment = 'Producao',
    [string]$NotionToken,
    [string]$ZeevToken,
    [string]$ZeevBaseUrl,
    [string]$DatabaseId,
    [string]$DataSourceId,
    [string]$NotionConfigPath,
    [string]$ZeevConfigPath,
    [string]$CostCenterUser,
    [string]$DataDirectory,
    [switch]$SkipZeev,
    [ValidateRange(1,120)][int]$TimeoutSeconds = 30
)
# 100% silencioso: sem janelas, sem perguntas, sem barras de progresso.
$ProgressPreference = 'SilentlyContinue'
$VerbosePreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
$WarningPreference = 'Continue'
$ErrorActionPreference = 'Stop'
$script:InventarioSilentBundle = $true
$script:InventarioDefaultApply = $true
$script:InventarioEmbeddedResponsaveisJson = @'
{
  "schemaVersion": 1,
  "genericNames": ["local service", "network service", "local system", "default user", "default account", "nt authority system", "N/A", "None", "Unknown", "Não identificado", "Serviço local", "Serviço de rede"],
  "genericWords": ["administrador", "administrator", "admin", "adm", "suporte", "ti", "usuario", "user", "guest", "convidado", "defaultuser", "system", "localservice", "networkservice", "dell", "hp", "pc", "notebook", "desktop", "recepcao", "servico", "servicos", "service", "svc", "helpdesk", "tecnico", "tecnica", "financeiro", "compras", "estoque", "contabilidade", "producao", "rh", "portaria", "compartilhado", "shared", "scanner", "backup", "sistema", "sistemas"],
  "genericPrefixes": ["admin", "administrador", "administrator", "usuario", "user", "defaultuser", "suporte", "svc", "pc", "desktop", "notebook", "dell", "hp", "faz"]
}
'@
$script:InventarioEmbeddedCostCentersJson = @'
{
  "schemaVersion": 1,
  "costCenters": [
    {
      "code": "2",
      "name": "Viveiro RS"
    },
    {
      "code": "3",
      "name": "Viveiro Oliveiras"
    },
    {
      "code": "7",
      "name": "Viveiro Barba Negra"
    },
    {
      "code": "17",
      "name": "Viveiro BA"
    },
    {
      "code": "18",
      "name": "Viveiro ES"
    },
    {
      "code": "19",
      "name": "Viveiro MS – Três Lagoas"
    },
    {
      "code": "40",
      "name": "Viveiro PR"
    },
    {
      "code": "93",
      "name": "Viveiro MS – Campo Grande"
    },
    {
      "code": "8",
      "name": "HF Gazola"
    },
    {
      "code": "9",
      "name": "HF Calderon I"
    },
    {
      "code": "10",
      "name": "HF Calderon II"
    },
    {
      "code": "12",
      "name": "HF Nogueiras"
    },
    {
      "code": "13",
      "name": "HF Souza"
    },
    {
      "code": "14",
      "name": "HF Meri Teresinha"
    },
    {
      "code": "22",
      "name": "HF Comerlato"
    },
    {
      "code": "25",
      "name": "HF Antenas"
    },
    {
      "code": "26",
      "name": "HF Astir"
    },
    {
      "code": "27",
      "name": "HF Três Pia"
    },
    {
      "code": "28",
      "name": "HF Papaleo I"
    },
    {
      "code": "29",
      "name": "HF Papaleo II"
    },
    {
      "code": "30",
      "name": "HF Feijó"
    },
    {
      "code": "31",
      "name": "HF Carpelo"
    },
    {
      "code": "47",
      "name": "HF Camélia"
    },
    {
      "code": "48",
      "name": "HF Mercosul"
    },
    {
      "code": "49",
      "name": "HF Camelinha"
    },
    {
      "code": "4",
      "name": "Olival Barra"
    },
    {
      "code": "15",
      "name": "Olival Caçapava"
    },
    {
      "code": "50",
      "name": "Olival Dalvane"
    },
    {
      "code": "51",
      "name": "Olival Sentinela"
    },
    {
      "code": "52",
      "name": "Olival Prosperato"
    },
    {
      "code": "62",
      "name": "Olival Gustavo"
    },
    {
      "code": "16",
      "name": "Fazenda São Sepé"
    },
    {
      "code": "56",
      "name": "Ovinos"
    },
    {
      "code": "57",
      "name": "Bovinos"
    },
    {
      "code": "58",
      "name": "Piscicultura"
    },
    {
      "code": "94",
      "name": "Unidade Boi Preto"
    },
    {
      "code": "20",
      "name": "Agroindústria Caçapava"
    },
    {
      "code": "21",
      "name": "Empório Prosperato"
    },
    {
      "code": "59",
      "name": "Agroindústria Faz. Prosperato"
    },
    {
      "code": "61",
      "name": "Indústria Nozes"
    },
    {
      "code": "66",
      "name": "Direção Prosperato"
    },
    {
      "code": "300",
      "name": "Site Empório"
    },
    {
      "code": "301",
      "name": "Revenda Empório"
    },
    {
      "code": "302",
      "name": "PDV UBR Empório"
    },
    {
      "code": "303",
      "name": "CD Guaíba Empório"
    },
    {
      "code": "304",
      "name": "Revenda Caçapava"
    },
    {
      "code": "6",
      "name": "Caminhões"
    },
    {
      "code": "33",
      "name": "Veículos Leves"
    },
    {
      "code": "36",
      "name": "Prestação Serviços Oliveiras"
    },
    {
      "code": "5",
      "name": "Gente e Gestão"
    },
    {
      "code": "43",
      "name": "Contabilidade"
    },
    {
      "code": "45",
      "name": "Direção"
    },
    {
      "code": "46",
      "name": "Marcenaria"
    },
    {
      "code": "54",
      "name": "Suprimentos"
    },
    {
      "code": "63",
      "name": "Recursos Humanos"
    },
    {
      "code": "65",
      "name": "Tecnologia da Informação"
    },
    {
      "code": "67",
      "name": "Comercial"
    },
    {
      "code": "68",
      "name": "SST"
    },
    {
      "code": "69",
      "name": "Qualidade e P&D"
    },
    {
      "code": "24",
      "name": "Tecnoplanta Serviços"
    },
    {
      "code": "55",
      "name": "Planejamento"
    },
    {
      "code": "71",
      "name": "Mão de obra campo"
    },
    {
      "code": "72",
      "name": "Máq. e equipamento campo"
    },
    {
      "code": "80",
      "name": "Projeto Quilajas"
    }
  ],
  "ignoredTeamSuffixes": [
    "24"
  ],
  "aliases": {
    "Departamento Pessoal": "5",
    "DP": "5",
    "Gente e Gestão": "5",
    "Gestão de Pessoas": "5",
    "Comercial": "67",
    "Vendas": "67",
    "Recursos Humanos": "63",
    "RH": "63",
    "TI": "65",
    "Tecnologia da Informação": "65",
    "Tecnologia da Informacao": "65",
    "Contabilidade": "43",
    "Financeiro Contábil": "43",
    "SST": "68",
    "Segurança do Trabalho": "68",
    "Saúde e Segurança do Trabalho": "68",
    "Suprimentos": "54",
    "Compras": "54",
    "Planejamento": "55",
    "Direção": "45",
    "Diretoria": "45",
    "Qualidade e P&D": "69",
    "Qualidade": "69",
    "Marcenaria": "46"
  },
  "userOverrides": {
    "tais.oliveira": "5"
  }
}
'@
$script:InventarioEmbeddedNotionPrivateJson = @'
{
  "schemaVersion": 1,
  "environment": "Producao",
  "token": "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"
}
'@
$script:InventarioEmbeddedZeevPrivateJson = @'
{
    "baseUrl":  "https://tecnoplanta.zeev.it",
    "token":  "Uvb7C7pE7oS2SX%2Fd%2FfZZXtimi4mnsuu2D1GGijklAOBKYni3tUutvB7ItokEZBJ45Ugmhuv%2BM927iRKrJho7ErDr4U2W77hV6897dagw%2BGg%3D"
}
'@
# ---- início Validacao.psm1 ----
function ConvertTo-NormalizedIdentifier {
    [CmdletBinding()]
    param([AllowNull()][AllowEmptyString()][string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return '' }
    $Value.Trim().ToUpperInvariant()
}

function Test-AssetIdentifier {
    [CmdletBinding()]
    param([AllowNull()][AllowEmptyString()][string]$Value)
    $normalized = ConvertTo-NormalizedIdentifier $Value
    $generic = $normalized -replace '[\s._/-]', ''
    if ($generic -in @('', 'NA', 'NONE', 'NULL', 'UNKNOWN', 'DEFAULT', 'DEFAULTSTRING', 'SYSTEMSERIALNUMBER',
            'TOBEFILLEDBYOEM', 'NOTSPECIFIED', 'NOTAPPLICABLE', 'NOTAVAILABLE', 'INVALID', 'OEM',
            'SERIALNUMBER', '123456789', '0123456789')) { return $false }
    if ($generic -match '^(0+|F+)$') { return $false }
    if ($normalized.Length -gt 100 -or $normalized -match '[\x00-\x1f\x7f]') { return $false }
    if ($normalized -match '^[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}$') { return $false }
    if ($normalized -match '^([0-9A-F]{2}[:-]){5}[0-9A-F]{2}$') { return $false }
    return $true
}

function Get-AssetIdentity {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Manufacturer, [AllowNull()][string]$BiosSerial, [AllowNull()][string]$ProductSerial)
    $serial = ConvertTo-NormalizedIdentifier $BiosSerial
    $product = ConvertTo-NormalizedIdentifier $ProductSerial
    $valid = Test-AssetIdentifier $serial
    $reason = ''
    $isDell = $Manufacturer -match '(?i)^\s*Dell(?:\b|\s)'
    if (-not $valid) { $reason = 'Serial BIOS inválido ou ausente; conferir identificação física.' }
    elseif ((Test-AssetIdentifier $product) -and $product -ne $serial) {
        $valid = $false
        $reason = 'Seriais da BIOS e do produto são diferentes; conferir identificação física.'
    }
    elseif ($isDell -and $serial -notmatch '^([A-Z0-9]{5}|[A-Z0-9]{7})$') {
        # Formatos Dell fora de 5/7 caracteres precisam de conferência física, não de conversão automática.
        $valid = $false
        $reason = 'Formato da Service Tag Dell não reconhecido; conferir identificação física.'
    }
    [pscustomobject][ordered]@{
        AssetId = $(if ($valid) { $serial } else { '' })
        SerialNumber = $(if (Test-AssetIdentifier $serial) { $serial } else { '' })
        ServiceTag = $(if ($valid -and $isDell) { $serial } else { '' })
        IsValid = [bool]$valid
        RequiresReview = [bool](-not $valid)
        Reason = $reason
    }
}
# ---- fim Validacao.psm1 ----

# ---- início Sessao.psm1 ----
function Get-SessionValue($Object, [string]$Name, $Default = '') {
    if ($null -eq $Object) { return $Default }
    if ($Object -is [Collections.IDictionary]) {
        if ($Object.Contains($Name) -and $null -ne $Object[$Name]) { return $Object[$Name] }
    } elseif ($null -ne $Object.PSObject.Properties[$Name] -and $null -ne $Object.$Name) { return $Object.$Name }
    return $Default
}

function ConvertTo-SessionText($Value) {
    if ($Value -isnot [string] -or $Value.Length -gt 512 -or $Value -match '[\x00-\x1f\x7f]') { return '' }
    return $Value.Trim()
}

function Resolve-WindowsInteractiveUser {
    [CmdletBinding()]
    param([AllowNull()][object[]]$Sessions, [bool]$Available = $true, [AllowEmptyString()][string]$ObservedAccount = '')
    $result = [pscustomobject][ordered]@{
        State = 'Unknown'; Account = ''; DisplayName = ''
        Source = $(if ($Available) { 'WTS' } else { 'Unavailable' })
        ObservedAccount = ConvertTo-SessionText $ObservedAccount
    }
    if (-not $Available) { return $result }
    $accounts = @{}
    $unidentified = $false
    foreach ($session in @($Sessions)) {
        if ($null -eq $session) { continue }
        $state = [string](Get-SessionValue $session 'State' '')
        if ($state -notin @('0','Active','WTSActive')) { continue }
        $user = ConvertTo-SessionText (Get-SessionValue $session 'UserName')
        $domain = ConvertTo-SessionText (Get-SessionValue $session 'Domain')
        # WTS is the authority; never substitute the executing account or console UserName.
        $account = ''
        if ($user -and ($user.Contains('@') -or $user.Contains('\'))) { $account = $user }
        elseif ($user -and $domain) { $account = $domain + '\' + $user }
        $account = ConvertTo-SessionText $account
        if (-not $account) { $unidentified = $true; continue }
        $display = ConvertTo-SessionText (Get-SessionValue $session 'DisplayName')
        if (-not $accounts.ContainsKey($account)) { $accounts[$account] = [pscustomobject]@{ Account = $account; DisplayName = $display } }
        elseif ($accounts[$account].DisplayName -ne $display) { $accounts[$account].DisplayName = '' }
    }
    if ($accounts.Count -gt 1) { $result.State = 'Ambiguous'; return $result }
    if ($accounts.Count -eq 1 -and -not $unidentified) {
        $candidate = @($accounts.Values)[0]
        $result.State = 'Resolved'; $result.Account = $candidate.Account; $result.DisplayName = $candidate.DisplayName
    }
    return $result
}

function Initialize-WindowsSessionNative {
    if ('InventarioTI.Native.InteractiveSessions' -as [type]) { return }
    # Only local, read-only Windows APIs. No token access, directory lookup or network server.
    $definition = @'
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.InteropServices;
namespace InventarioTI.Native {
    public sealed class InteractiveSession {
        public int SessionId;
        public int State;
        public string Domain;
        public string UserName;
        public string DisplayName;
    }
    public static class InteractiveSessions {
        [StructLayout(LayoutKind.Sequential)]
        private struct SessionInfo { public int Id; public IntPtr Name; public int State; }
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct UserInfo10 {
            [MarshalAs(UnmanagedType.LPWStr)] public string Name;
            [MarshalAs(UnmanagedType.LPWStr)] public string Comment;
            [MarshalAs(UnmanagedType.LPWStr)] public string UserComment;
            [MarshalAs(UnmanagedType.LPWStr)] public string FullName;
        }
        [DllImport("wtsapi32.dll", EntryPoint = "WTSEnumerateSessionsW", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool Enumerate(IntPtr server, int reserved, int version, out IntPtr sessions, out int count);
        [DllImport("wtsapi32.dll", EntryPoint = "WTSQuerySessionInformationW", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool Query(IntPtr server, int id, int infoClass, out IntPtr data, out int bytes);
        [DllImport("wtsapi32.dll", EntryPoint = "WTSFreeMemory")]
        private static extern void Free(IntPtr data);
        [DllImport("netapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern int NetUserGetInfo(string server, string user, int level, out IntPtr data);
        [DllImport("netapi32.dll", ExactSpelling = true)]
        private static extern int NetApiBufferFree(IntPtr data);
        private static string ReadText(int id, int infoClass) {
            IntPtr data = IntPtr.Zero;
            int bytes;
            try {
                if (!Query(IntPtr.Zero, id, infoClass, out data, out bytes)) throw new Win32Exception(Marshal.GetLastWin32Error());
                if (data == IntPtr.Zero || bytes < 2) return String.Empty;
                if (bytes > 1026 || (bytes % 2) != 0) throw new InvalidOperationException("Invalid session text.");
                return Marshal.PtrToStringUni(data, bytes / 2).TrimEnd('\0');
            } finally { if (data != IntPtr.Zero) Free(data); }
        }
        private static string ReadLocalFullName(string domain, string user) {
            // Do not resolve a domain account against a same-named local account.
            if (!String.Equals(domain, Environment.MachineName, StringComparison.OrdinalIgnoreCase) && domain != ".") return String.Empty;
            if (String.IsNullOrWhiteSpace(user) || user.IndexOfAny(new char[] { '\\', '@' }) >= 0) return String.Empty;
            IntPtr data = IntPtr.Zero;
            try {
                if (NetUserGetInfo(null, user, 10, out data) != 0 || data == IntPtr.Zero) return String.Empty;
                UserInfo10 value = (UserInfo10)Marshal.PtrToStructure(data, typeof(UserInfo10));
                return value.FullName ?? String.Empty;
            } catch { return String.Empty; }
            finally { if (data != IntPtr.Zero) NetApiBufferFree(data); }
        }
        private static InteractiveSession[] ReadActive(bool includeFullName) {
            IntPtr data = IntPtr.Zero;
            int count;
            try {
                if (!Enumerate(IntPtr.Zero, 0, 1, out data, out count)) throw new Win32Exception(Marshal.GetLastWin32Error());
                if (count < 0 || count > 4096 || (count > 0 && data == IntPtr.Zero)) throw new InvalidOperationException("Invalid session list.");
                int size = Marshal.SizeOf(typeof(SessionInfo));
                List<InteractiveSession> rows = new List<InteractiveSession>();
                for (int index = 0; index < count; index++) {
                    SessionInfo item = (SessionInfo)Marshal.PtrToStructure(IntPtr.Add(data, checked(index * size)), typeof(SessionInfo));
                    if (item.State != 0) continue;
                    string user = ReadText(item.Id, 5);
                    string domain = ReadText(item.Id, 7);
                    rows.Add(new InteractiveSession { SessionId = item.Id, State = item.State, Domain = domain, UserName = user, DisplayName = includeFullName ? ReadLocalFullName(domain, user) : String.Empty });
                }
                return rows.ToArray();
            } finally { if (data != IntPtr.Zero) Free(data); }
        }
        public static InteractiveSession[] Read() {
            // A login, logout or session change during collection requires a fresh manual review.
            InteractiveSession[] first = ReadActive(true);
            InteractiveSession[] second = ReadActive(false);
            if (first.Length != second.Length) throw new InvalidOperationException("Session list changed.");
            Dictionary<int, InteractiveSession> observed = new Dictionary<int, InteractiveSession>();
            foreach (InteractiveSession row in first) observed.Add(row.SessionId, row);
            foreach (InteractiveSession row in second) {
                InteractiveSession prior;
                if (!observed.TryGetValue(row.SessionId, out prior) || !String.Equals(row.UserName, prior.UserName, StringComparison.OrdinalIgnoreCase) || !String.Equals(row.Domain, prior.Domain, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Session account changed.");
            }
            return first;
        }
    }
}
'@
    try { Add-Type -TypeDefinition $definition -Language CSharp -ErrorAction Stop }
    catch { if (-not ('InventarioTI.Native.InteractiveSessions' -as [type])) { throw 'Consulta de sessões indisponível.' } }
}

function Get-WindowsSessionRows {
    [CmdletBinding()]
    param()
    Initialize-WindowsSessionNative
    [InventarioTI.Native.InteractiveSessions]::Read()
}

function Get-WindowsInteractiveUser {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$ObservedAccount = '')
    try { return Resolve-WindowsInteractiveUser -Sessions @(Get-WindowsSessionRows -ErrorAction Stop) -ObservedAccount $ObservedAccount }
    catch { return Resolve-WindowsInteractiveUser -Sessions @() -Available $false -ObservedAccount $ObservedAccount }
}
# ---- fim Sessao.psm1 ----

# ---- início Hardware.psm1 ----
function Get-HardwareValue($Object, [string]$Name, $Default = $null) {
    if ($null -eq $Object) { return $Default }
    if ($Object -is [Collections.IDictionary]) {
        if ($Object.Contains($Name) -and $null -ne $Object[$Name]) { return $Object[$Name] }
    } elseif ($null -ne $Object.PSObject.Properties[$Name] -and $null -ne $Object.$Name) { return $Object.$Name }
    return $Default
}

function Format-HardwareText([AllowNull()][string]$Text) {
    if ([string]::IsNullOrWhiteSpace($Text)) { return '' }
    (($Text -replace '(?i)\((R|TM|C)\)|[®™©]', '') -replace '\s+', ' ').Trim()
}

function Format-HardwareNumber([double]$Value) {
    $Value.ToString('0.##', [Globalization.CultureInfo]::InvariantCulture)
}

function Get-HardwareSnapshot {
    [CmdletBinding()]
    param()
    $snapshot = @{}
    $warnings = New-Object 'Collections.Generic.List[string]'
    $classes = [ordered]@{
        ComputerSystem = 'Win32_ComputerSystem'; Product = 'Win32_ComputerSystemProduct'; BIOS = 'Win32_BIOS'
        Processors = 'Win32_Processor'; Memory = 'Win32_PhysicalMemory'; Enclosures = 'Win32_SystemEnclosure'
        Video = 'Win32_VideoController'; OS = 'Win32_OperatingSystem'; Disks = 'Win32_DiskDrive'
    }
    foreach ($name in $classes.Keys) {
        try {
            $items = @(Get-CimInstance -ClassName $classes[$name] -OperationTimeoutSec 15 -ErrorAction Stop)
            if ($items.Count -eq 0) { $warnings.Add("$($classes[$name]): nenhum dado retornado.") }
            if ($name -in @('ComputerSystem', 'Product', 'BIOS', 'OS')) { $snapshot[$name] = $items | Select-Object -First 1 }
            else { $snapshot[$name] = $items }
        } catch {
            $snapshot[$name] = $null
            # Não copiar mensagens arbitrárias do provedor para exportações ou logs.
            $warnings.Add("$($classes[$name]): coleta indisponível ou sem permissão; revisar.")
        }
    }
    try { $snapshot.PhysicalDisks = @(Get-PhysicalDisk -ErrorAction Stop) }
    catch {
        $snapshot.PhysicalDisks = @()
        $warnings.Add('Get-PhysicalDisk: indisponível ou sem permissão; usando Win32_DiskDrive.')
    }
    # User identification is independent of hardware completeness. Failure requires manual responsibility.
    $observedAccount = [string](Get-HardwareValue $snapshot.ComputerSystem 'UserName' '')
    $snapshot.InteractiveUser = Get-WindowsInteractiveUser -ObservedAccount $observedAccount
    $snapshot.CollectionWarnings = $warnings.ToArray()
    return $snapshot
}

function ConvertFrom-HardwareSnapshot {
    [CmdletBinding()]
    param([Parameter(Mandatory)][Collections.IDictionary]$Snapshot)
    $warnings = New-Object 'Collections.Generic.List[string]'
    foreach ($warning in @(Get-HardwareValue $Snapshot 'CollectionWarnings' @())) { if ($warning) { $warnings.Add([string]$warning) } }
    $cs = Get-HardwareValue $Snapshot 'ComputerSystem'
    $bios = Get-HardwareValue $Snapshot 'BIOS'
    $product = Get-HardwareValue $Snapshot 'Product'
    $os = Get-HardwareValue $Snapshot 'OS'
    $manufacturer = Format-HardwareText (Get-HardwareValue $cs 'Manufacturer' '')
    $model = Format-HardwareText (Get-HardwareValue $cs 'Model' '')
    $biosSerial = [string](Get-HardwareValue $bios 'SerialNumber' '')
    $productSerial = [string](Get-HardwareValue $product 'IdentifyingNumber' '')
    $identity = Get-AssetIdentity $manufacturer $biosSerial $productSerial
    if (-not $identity.IsValid) { $warnings.Add($identity.Reason) }
    if (-not $manufacturer -or -not $model) { $warnings.Add('Fabricante ou modelo não identificado.') }

    $pcType = [int](Get-HardwareValue $cs 'PCSystemType' 0)
    $chassis = @(@(Get-HardwareValue $Snapshot 'Enclosures' @()) | ForEach-Object { Get-HardwareValue $_ 'ChassisTypes' @() })
    $computerType = 'Não classificado'
    $virtual = "$manufacturer $model" -match '(?i)virtual|VMware|VirtualBox|KVM|QEMU|Xen|HVM domU|Parallels|Amazon EC2|Google Compute'
    $server = [int](Get-HardwareValue $os 'ProductType' 0) -in @(2, 3) -or $pcType -in @(4, 5, 7) -or @($chassis | Where-Object { $_ -in @(17, 23, 28, 29) }).Count -gt 0 -or $model -match '(?i)\b(PowerEdge|ProLiant|ThinkSystem|PRIMERGY|Server)\b'
    if (-not $virtual -and -not $server) {
        if ($model -match '(?i)\bnetbook\b') { $computerType = 'Netbook' }
        elseif ($pcType -eq 2 -or @($chassis | Where-Object { $_ -in @(8, 9, 10, 11, 14, 30, 31, 32) }).Count -gt 0) { $computerType = 'Notebook' }
        elseif ($pcType -in @(1, 3) -or @($chassis | Where-Object { $_ -in @(3, 4, 5, 6, 7, 13, 15, 16, 35, 36) }).Count -gt 0) { $computerType = 'Desktop' }
    }
    if ($computerType -eq 'Não classificado') { $warnings.Add('Tipo do computador não classificado; requer confirmação manual (inclusive servidor/VM).') }

    $processors = @(@(Get-HardwareValue $Snapshot 'Processors' @()) | ForEach-Object {
        $name = Format-HardwareText (Get-HardwareValue $_ 'Name' '')
        $name = $name -replace '(?i)^\d+(st|nd|rd|th) Gen\s+(?=Intel Core\b)', ''
        if ($name) { $name }
    })
    $processorText = ($processors -join ' + ')
    if (-not $processorText) { $processorText = 'Processador não identificado'; $warnings.Add($processorText) }

    $memoryTypes = @{ 20='DDR'; 21='DDR2'; 22='DDR2 FB-DIMM'; 24='DDR3'; 26='DDR4'; 27='LPDDR'; 28='LPDDR2'; 29='LPDDR3'; 30='LPDDR4'; 34='DDR5'; 35='LPDDR5' }
    $modules = @()
    $totalBytes = [double]0
    $memoryKnown = $true
    foreach ($module in @(Get-HardwareValue $Snapshot 'Memory' @())) {
        if ($null -eq $module) { continue }
        $capacity = [double](Get-HardwareValue $module 'Capacity' 0)
        $typeCode = [int](Get-HardwareValue $module 'SMBIOSMemoryType' 0)
        $technology = ''
        if ($memoryTypes.ContainsKey($typeCode)) { $technology = $memoryTypes[$typeCode] }
        else {
            $fallback = [int](Get-HardwareValue $module 'MemoryType' 0)
            if ($fallback -in @(20, 21, 22, 24, 26)) { $technology = $memoryTypes[$fallback] }
        }
        if (-not $technology -or $capacity -le 0) { $memoryKnown = $false }
        if ($capacity -gt 0) { $totalBytes += $capacity }
        $modules += [pscustomobject]@{ CapacityBytes = $capacity; Technology = $technology }
    }
    if ($modules.Count -eq 0) { $memoryKnown = $false }
    $technologyText = (@($modules | ForEach-Object { $_.Technology } | Where-Object { $_ } | Select-Object -Unique) -join '/')
    $memoryText = 'RAM não identificada'
    if ($totalBytes -gt 0) {
        $memoryText = (Format-HardwareNumber ($totalBytes / 1GB)) + 'GB'
        if ($technologyText) { $memoryText += " $technologyText" }
        if (@($modules | Where-Object { -not $_.Technology }).Count -gt 0) { $memoryText += ' (tecnologia não identificada)' }
        if (@($modules | Where-Object { $_.CapacityBytes -le 0 }).Count -gt 0) { $memoryText += ' (capacidade parcial)' }
    }
    if (-not $memoryKnown) { $warnings.Add('Memória RAM: capacidade ou tecnologia incompleta; revisar.') }

    $physicalDisks = @(@(Get-HardwareValue $Snapshot 'PhysicalDisks' @()) | Where-Object { $null -ne $_ })
    $diskDrives = @(@(Get-HardwareValue $Snapshot 'Disks' @()) | Where-Object { $null -ne $_ })
    $storageFallback = $diskDrives.Count -eq 0
    if ($storageFallback) {
        $diskDrives = $physicalDisks
        if ($diskDrives.Count -gt 0) { $warnings.Add('Win32_DiskDrive indisponível/vazio; discos identificados somente pelo Storage, revisar conexão física.') }
    }
    $disks = @()
    $storageKnown = $true
    foreach ($drive in $diskDrives) {
        $diskModel = Format-HardwareText (Get-HardwareValue $drive 'Model' (Get-HardwareValue $drive 'FriendlyName' ''))
        $diskSerial = ConvertTo-NormalizedIdentifier (Get-HardwareValue $drive 'SerialNumber' '')
        $size = [double](Get-HardwareValue $drive 'Size' 0)
        $interface = [string](Get-HardwareValue $drive 'InterfaceType' '')
        $pnp = [string](Get-HardwareValue $drive 'PNPDeviceID' '')
        $rawMedia = [string](Get-HardwareValue $drive 'MediaType' '')
        if ("$interface $pnp" -match '(?i)USB|USBSTOR' -or $rawMedia -match '(?i)removable' -or $diskModel -match '(?i)virtual|VMware|VBOX|QEMU|Xen|Storage Space') { continue }
        $physical = $null
        if ($storageFallback) { $physical = $drive }
        else {
            $matches = @()
            if (Test-AssetIdentifier $diskSerial) {
                $matches = @($physicalDisks | Where-Object { (ConvertTo-NormalizedIdentifier (Get-HardwareValue $_ 'SerialNumber' '')) -eq $diskSerial })
            }
            if ($matches.Count -eq 0 -and $diskModel -and $size -gt 0) {
                # Só cruzar por modelo/capacidade se ambos os provedores tiverem uma única unidade candidata sem seriais conflitantes.
                $sameDrives = @($diskDrives | Where-Object { (Get-HardwareValue $_ 'Model' '') -eq $diskModel -and [double](Get-HardwareValue $_ 'Size' 0) -eq $size })
                if ($sameDrives.Count -eq 1) {
                    $matches = @($physicalDisks | Where-Object {
                        $otherSerial = ConvertTo-NormalizedIdentifier (Get-HardwareValue $_ 'SerialNumber' '')
                        (Get-HardwareValue $_ 'FriendlyName' '') -eq $diskModel -and [double](Get-HardwareValue $_ 'Size' 0) -eq $size -and
                        (-not (Test-AssetIdentifier $diskSerial) -or -not (Test-AssetIdentifier $otherSerial) -or $otherSerial -eq $diskSerial)
                    })
                }
            }
            if ($matches.Count -eq 1) { $physical = $matches[0] }
        }
        $bus = [string](Get-HardwareValue $physical 'BusType' '')
        $busTypes = @{ '1'='SCSI'; '2'='ATAPI'; '3'='ATA'; '4'='IEEE 1394'; '6'='Fibre Channel'; '7'='USB'; '8'='RAID'; '9'='iSCSI'; '10'='SAS'; '11'='SATA'; '12'='SD'; '13'='MMC'; '14'='Virtual'; '15'='File Backed Virtual'; '16'='Storage Spaces'; '17'='NVMe' }
        if ($busTypes.ContainsKey($bus)) { $bus = $busTypes[$bus] }
        if ($bus -match '(?i)^(USB|SD|MMC|Virtual|File Backed Virtual|Storage Spaces|iSCSI|Fibre Channel|IEEE 1394)$') { continue }
        $media = [string](Get-HardwareValue $physical 'MediaType' '')
        switch ($media) { '3' { $media = 'HDD' }; '4' { $media = 'SSD' }; '5' { $media = 'SCM' } }
        if ($media -notin @('SSD', 'HDD', 'SCM')) { $media = 'Não identificado'; $storageKnown = $false }
        if ($size -le 0) { $storageKnown = $false }
        if ($bus -eq 'RAID') { $storageKnown = $false; $warnings.Add('Disco apresentado por RAID: capacidade física pode estar abstraída; revisar.') }
        $capacityText = 'capacidade não identificada'
        if ($size -ge 1e12) { $capacityText = (Format-HardwareNumber ([math]::Round($size / 1e12, 2))) + 'TB' }
        elseif ($size -gt 0) { $capacityText = (Format-HardwareNumber ([math]::Round($size / 1e9))) + 'GB' }
        $diskText = $(if ($media -eq 'Não identificado') { 'Armazenamento não identificado' } else { $media })
        if ($bus -eq 'NVMe') { $diskText += ' NVMe' }
        $diskText += " $capacityText"
        $disks += [pscustomobject][ordered]@{
            Model = $diskModel; SerialNumber = $diskSerial; SizeBytes = $size
            CapacityGB = [math]::Round($size / 1e9, 2); MediaType = $media; BusType = $bus
            Source = $(if ($storageFallback) { 'Get-PhysicalDisk' } elseif ($null -ne $physical) { 'Win32_DiskDrive + Get-PhysicalDisk' } else { 'Win32_DiskDrive' })
            Description = $diskText
        }
    }
    if ($disks.Count -eq 0) { $storageKnown = $false }
    $diskText = (@($disks | ForEach-Object { $_.Description }) -join ' + ')
    if (-not $diskText) { $diskText = 'Armazenamento não identificado' }
    if (-not $storageKnown) { $warnings.Add('Armazenamento: tipo ou capacidade não identificado; revisar.') }

    $gpus = @(@(Get-HardwareValue $Snapshot 'Video' @()) | Sort-Object @{Expression={ if ((Get-HardwareValue $_ 'PNPDeviceID' '') -match '^PCI\\') { 0 } else { 1 } }} | ForEach-Object {
        $gpuName = Format-HardwareText (Get-HardwareValue $_ 'Name' '')
        $virtualGpu = $gpuName -match '(?i)virtual|parsec|mv video hook|remote|mirroring|mirror driver|RDP|Citrix|Indirect Display|spacedesk|VMware|VirtualBox|Hyper-V|VirtIO|QXL|Basic Render Driver'
        if ($gpuName -and -not $virtualGpu) { $gpuName }
    } | Select-Object -Unique)
    $gpuText = ($gpus -join ' + ')
    if (-not $gpuText) { $gpuText = 'GPU não identificada'; $warnings.Add($gpuText) }
    $basicGpu = @($gpus | Where-Object { $_ -match '(?i)Microsoft Basic Display|adaptador.*básico|basic render' }).Count -gt 0
    if ($basicGpu) { $warnings.Add('Driver de vídeo genérico: GPU física não confirmada; revisar.') }
    $osName = Format-HardwareText (Get-HardwareValue $os 'Caption' '')
    $osName = ($osName -replace '(?i)^Microsoft\s+', '').Trim()
    if (-not $osName) { $osName = 'Sistema operacional não identificado'; $warnings.Add($osName) }
    $complete = $processors.Count -gt 0 -and $memoryKnown -and $storageKnown -and $gpus.Count -gt 0 -and -not $basicGpu -and $null -ne $os -and $osName -ne 'Sistema operacional não identificado'
    $collectedWarnings = @(Get-HardwareValue $Snapshot 'CollectionWarnings' @())
    if ($collectedWarnings.Count -gt 0) { $complete = $false }
    $interactiveUser = Get-HardwareValue $Snapshot 'InteractiveUser'
    if ($null -eq $interactiveUser) {
        # Historical snapshots did not record WTS. Preserve their original account without treating it as a new collection.
        $legacyAccount = [string](Get-HardwareValue $cs 'UserName' '')
        $interactiveUser = [pscustomobject][ordered]@{
            State = $(if ($legacyAccount) { 'Resolved' } else { 'Unknown' })
            Account = $legacyAccount; DisplayName = ''; Source = 'Legacy'; ObservedAccount = $legacyAccount
        }
    }
    [pscustomobject][ordered]@{
        SchemaVersion = 1
        ApplicationVersion = '0.1.0'
        CollectedAt = [DateTimeOffset]::UtcNow.ToString('o')
        ComputerName = [string](Get-HardwareValue $cs 'Name' $env:COMPUTERNAME)
        LoggedOnUser = $(if ((Get-HardwareValue $interactiveUser 'State') -eq 'Resolved') { [string](Get-HardwareValue $interactiveUser 'Account' '') } else { '' })
        InteractiveUser = $interactiveUser
        Original = [pscustomobject][ordered]@{ Manufacturer = [string](Get-HardwareValue $cs 'Manufacturer' ''); Model = [string](Get-HardwareValue $cs 'Model' ''); BiosSerialNumber = $biosSerial; ProductSerialNumber = $productSerial }
        Identity = $identity
        Hardware = [pscustomobject][ordered]@{
            Manufacturer = $manufacturer; Model = $model; ComputerType = $computerType; Processors = @($processors)
            Memory = [pscustomobject][ordered]@{ CapacityBytes = $totalBytes; CapacityGB = $totalBytes / 1GB; Technology = $technologyText; Modules = @($modules) }
            Disks = @($disks); GPUs = @($gpus); OperatingSystem = $osName
            Configuration = "$processorText | $memoryText | $diskText | $gpuText | $osName"
            ConfigurationComplete = [bool]$complete
        }
        Manual = [pscustomobject][ordered]@{ Status = ''; Location = ''; CostCenter = ''; Responsible = '' }
        Warnings = @($warnings.ToArray() | Select-Object -Unique)
        ReviewRequired = [bool]($warnings.Count -gt 0 -or -not $complete -or -not $identity.IsValid)
    }
}
# ---- fim Hardware.psm1 ----

# ---- início Inventario.psm1 ----
function Test-InventoryDocument {
    [CmdletBinding()]
    param([AllowNull()]$Inventory)
    $issues = New-Object 'Collections.Generic.List[string]'
    # Contrato fechado impede exportar objetos arbitrários, headers e propriedades de credenciais.
    function Test-ObjectFields($Value, [string[]]$Fields, [string]$Path, [string[]]$OptionalFields = @()) {
        if ($null -eq $Value -or $Value -isnot [pscustomobject]) { $issues.Add("$Path deve ser um objeto JSON."); return $false }
        $names = @($Value.PSObject.Properties | ForEach-Object { $_.Name })
        foreach ($field in $Fields) { if ($field -notin $names) { $issues.Add("$Path.$field ausente.") } }
        foreach ($name in $names) { if ($name -notin $Fields -and $name -notin $OptionalFields) { $issues.Add("$Path contém propriedade não permitida: $name") } }
        return @($Fields | Where-Object { $_ -notin $names }).Count -eq 0
    }
    function Test-TextFields($Value, [string[]]$Fields, [string]$Path) {
        foreach ($name in $Fields) {
            if ($Value.$name -isnot [string] -or $Value.$name.Length -gt 20000 -or $Value.$name -match '(?i)(ntn_|secret_)[a-z0-9]{12,}|Bearer\s+\S+') { $issues.Add("$Path.$name deve ser texto sem credenciais (máximo 20000 caracteres).") }
        }
    }
    function Test-NonNegativeNumber($Value) {
        if ($Value -isnot [byte] -and $Value -isnot [int16] -and $Value -isnot [int] -and $Value -isnot [long] -and $Value -isnot [uint16] -and $Value -isnot [uint32] -and $Value -isnot [uint64] -and $Value -isnot [single] -and $Value -isnot [double] -and $Value -isnot [decimal]) { return $false }
        return [double]$Value -ge 0 -and -not [double]::IsNaN([double]$Value) -and -not [double]::IsInfinity([double]$Value)
    }
    $top = @('SchemaVersion','ApplicationVersion','CollectedAt','ComputerName','LoggedOnUser','Original','Identity','Hardware','Manual','Warnings','ReviewRequired')
    if (Test-ObjectFields $Inventory $top 'Inventory' @('InteractiveUser')) {
        if ($Inventory.SchemaVersion -isnot [int] -or $Inventory.SchemaVersion -ne 1) { $issues.Add('SchemaVersion incompatível; esperado 1.') }
        Test-TextFields $Inventory @('ApplicationVersion','CollectedAt','ComputerName','LoggedOnUser') 'Inventory'
        if ($null -ne $Inventory.PSObject.Properties['InteractiveUser']) {
            $session = $Inventory.InteractiveUser
            $sessionFields = @('State','Account','DisplayName','Source','ObservedAccount')
            if (Test-ObjectFields $session $sessionFields 'InteractiveUser') {
                Test-TextFields $session $sessionFields 'InteractiveUser'
                foreach ($field in $sessionFields) {
                    if ($session.$field -is [string] -and ($session.$field.Length -gt 512 -or $session.$field -match '[\x00-\x1f\x7f]')) { $issues.Add("InteractiveUser.$field deve ter até 512 caracteres sem controles.") }
                }
                if ($session.State -notin @('Resolved','Ambiguous','Unknown')) { $issues.Add('InteractiveUser.State inválido.') }
                if ($session.Source -notin @('WTS','Unavailable','Legacy')) { $issues.Add('InteractiveUser.Source inválido.') }
                if ($session.Account -cne $Inventory.LoggedOnUser) { $issues.Add('InteractiveUser.Account deve corresponder a LoggedOnUser.') }
                if ($session.State -eq 'Resolved') {
                    if ([string]::IsNullOrWhiteSpace([string]$session.Account) -or $session.Source -eq 'Unavailable') { $issues.Add('Sessão resolvida exige conta e fonte disponível.') }
                } elseif ($session.Account -ne '' -or $session.DisplayName -ne '') { $issues.Add('Sessão não resolvida não pode preencher conta ou nome.') }
                if ($session.Source -eq 'Unavailable' -and $session.State -ne 'Unknown') { $issues.Add('Fonte indisponível exige estado Unknown.') }
            }
        }
        $date = [DateTimeOffset]::MinValue
        if (-not [DateTimeOffset]::TryParse([string]$Inventory.CollectedAt, [ref]$date)) { $issues.Add('CollectedAt inválido.') }
        if ($Inventory.ReviewRequired -isnot [bool]) { $issues.Add('ReviewRequired deve ser booleano.') }
        if ($Inventory.Warnings -isnot [array]) { $issues.Add('Warnings deve ser uma lista.') }
        else { foreach ($warning in $Inventory.Warnings) { if ($warning -isnot [string] -or $warning -match '(?i)(ntn_|secret_)[a-z0-9]{12,}|Bearer\s+\S+') { $issues.Add('Aviso inválido ou contendo credenciais.') } } }
        $originalFields = @('Manufacturer','Model','BiosSerialNumber','ProductSerialNumber')
        if (Test-ObjectFields $Inventory.Original $originalFields 'Original') { Test-TextFields $Inventory.Original $originalFields 'Original' }
        $idFields = @('AssetId','SerialNumber','ServiceTag','IsValid','RequiresReview','Reason')
        if (Test-ObjectFields $Inventory.Identity $idFields 'Identity') {
            Test-TextFields $Inventory.Identity @('AssetId','SerialNumber','ServiceTag','Reason') 'Identity'
            if ($Inventory.Identity.IsValid -isnot [bool] -or $Inventory.Identity.RequiresReview -isnot [bool]) { $issues.Add('Indicadores de identidade devem ser booleanos.') }
            if ($Inventory.Identity.IsValid) {
                foreach ($field in @('AssetId','SerialNumber')) {
                    if ($Inventory.Identity.$field -isnot [string] -or -not (Test-AssetIdentifier $Inventory.Identity.$field) -or (ConvertTo-NormalizedIdentifier $Inventory.Identity.$field) -cne $Inventory.Identity.$field) { $issues.Add("Identity.$field inválido ou não normalizado.") }
                }
                if ($Inventory.Identity.AssetId -cne $Inventory.Identity.SerialNumber) { $issues.Add('Patrimônio deve corresponder ao serial válido.') }
            } elseif ($Inventory.Identity.AssetId -ne '' -or -not $Inventory.Identity.RequiresReview -or -not $Inventory.ReviewRequired) { $issues.Add('Identidade inválida deve bloquear patrimônio e exigir revisão.') }
        }
        $manualFields = @('Status','Location','CostCenter','Responsible')
        if (Test-ObjectFields $Inventory.Manual $manualFields 'Manual') { Test-TextFields $Inventory.Manual $manualFields 'Manual' }
        $hardwareFields = @('Manufacturer','Model','ComputerType','Processors','Memory','Disks','GPUs','OperatingSystem','Configuration','ConfigurationComplete')
        if (Test-ObjectFields $Inventory.Hardware $hardwareFields 'Hardware') {
            $hardware = $Inventory.Hardware
            Test-TextFields $hardware @('Manufacturer','Model','ComputerType','OperatingSystem','Configuration') 'Hardware'
            if ($hardware.ConfigurationComplete -isnot [bool]) { $issues.Add('ConfigurationComplete deve ser booleano.') }
            if ($hardware.ComputerType -notin @('Notebook','Desktop','Netbook','Não classificado')) { $issues.Add('ComputerType inválido.') }
            foreach ($name in @('Processors','GPUs')) {
                if ($hardware.$name -isnot [array]) { $issues.Add("$name deve ser lista.") }
                else { foreach ($text in $hardware.$name) { if ($text -isnot [string]) { $issues.Add("$name contém item inválido.") } } }
            }
            if (Test-ObjectFields $hardware.Memory @('CapacityBytes','CapacityGB','Technology','Modules') 'Memory') {
                Test-TextFields $hardware.Memory @('Technology') 'Memory'
                foreach ($name in @('CapacityBytes','CapacityGB')) { if (-not (Test-NonNegativeNumber $hardware.Memory.$name)) { $issues.Add("Memory.$name inválido.") } }
                if ($hardware.Memory.Modules -isnot [array]) { $issues.Add('Memory.Modules deve ser lista.') }
                else {
                    foreach ($module in $hardware.Memory.Modules) {
                        if (Test-ObjectFields $module @('CapacityBytes','Technology') 'Memory.Modules[]') {
                            Test-TextFields $module @('Technology') 'Memory.Modules[]'
                            if (-not (Test-NonNegativeNumber $module.CapacityBytes)) { $issues.Add('Capacidade do módulo inválida.') }
                        }
                    }
                }
            }
            if ($hardware.Disks -isnot [array]) { $issues.Add('Disks deve ser lista.') }
            else {
                foreach ($disk in $hardware.Disks) {
                    if (Test-ObjectFields $disk @('Model','SerialNumber','SizeBytes','CapacityGB','MediaType','BusType','Source','Description') 'Disks[]') {
                        Test-TextFields $disk @('Model','SerialNumber','MediaType','BusType','Source','Description') 'Disks[]'
                        foreach ($name in @('SizeBytes','CapacityGB')) { if (-not (Test-NonNegativeNumber $disk.$name)) { $issues.Add("Disks[].$name inválido.") } }
                    }
                }
            }
            if (-not $hardware.ConfigurationComplete -and -not $Inventory.ReviewRequired) { $issues.Add('Configuração parcial exige revisão.') }
        }
        if ($issues.Count -eq 0) {
            $memory=$Inventory.Hardware.Memory
            $sum=[double]0
            foreach($module in $memory.Modules){$sum+=$module.CapacityBytes}
            $technologies=(@($memory.Modules | ForEach-Object {$_.Technology} | Where-Object {$_} | Select-Object -Unique) -join '/')
            if([math]::Abs($sum-$memory.CapacityBytes) -gt 1 -or [math]::Abs($memory.CapacityGB-$memory.CapacityBytes/1GB) -gt 0.01 -or $technologies -cne $memory.Technology){$issues.Add('Capacidade/tecnologia de memória inconsistente com os módulos.')}
            foreach($disk in $Inventory.Hardware.Disks){if([math]::Abs($disk.CapacityGB-[math]::Round($disk.SizeBytes/1e9,2)) -gt 0.01){$issues.Add('Capacidade de disco inconsistente com os bytes coletados.')}}
            if($Inventory.Hardware.ConfigurationComplete){
                $knownMemory=@('DDR','DDR2','DDR2 FB-DIMM','DDR3','DDR4','DDR5','LPDDR','LPDDR2','LPDDR3','LPDDR4','LPDDR5')
                if($memory.CapacityBytes -le 0 -or $memory.Modules.Count -eq 0 -or @($memory.Modules | Where-Object {$_.CapacityBytes -le 0 -or $_.Technology -notin $knownMemory}).Count -gt 0 -or $Inventory.Hardware.Disks.Count -eq 0 -or @($Inventory.Hardware.Disks | Where-Object {$_.SizeBytes -le 0 -or $_.MediaType -notin @('SSD','HDD','SCM')}).Count -gt 0 -or $Inventory.Hardware.Processors.Count -eq 0 -or $Inventory.Hardware.GPUs.Count -eq 0 -or -not $Inventory.Hardware.Configuration -or -not $Inventory.Hardware.OperatingSystem -or $Inventory.Hardware.Configuration -match '(?i)não identificad|capacidade parcial'){$issues.Add('Indicador completo contradiz os dados de hardware.')}
            }
            $expected = Get-AssetIdentity $Inventory.Original.Manufacturer $Inventory.Original.BiosSerialNumber $Inventory.Original.ProductSerialNumber
            foreach ($name in @('AssetId','SerialNumber','ServiceTag','IsValid','RequiresReview','Reason')) {
                if ($expected.$name -cne $Inventory.Identity.$name) { $issues.Add("Identity.$name diverge dos dados originais coletados.") }
            }
            if ($Inventory.Original.Manufacturer -ne $Inventory.Hardware.Manufacturer -or $Inventory.Original.Model -ne $Inventory.Hardware.Model) {
                # A normalização de marcas textuais/espaços pertence ao coletor; correção manual terá histórico na fase de interface.
                $normalize = { param($text) (($text -replace '(?i)\((R|TM|C)\)|[®™©]', '') -replace '\s+', ' ').Trim() }
                if ((& $normalize $Inventory.Original.Manufacturer) -cne $Inventory.Hardware.Manufacturer -or (& $normalize $Inventory.Original.Model) -cne $Inventory.Hardware.Model) { $issues.Add('Marca/modelo divergem dos dados originais.') }
            }
            if (($Inventory.Warnings.Count -gt 0 -or $Inventory.Identity.RequiresReview -or $Inventory.Hardware.ComputerType -eq 'Não classificado') -and -not $Inventory.ReviewRequired) { $issues.Add('Pendências exigem ReviewRequired.') }
        }
    }
    [pscustomobject]@{ IsValid = $issues.Count -eq 0; Errors = @($issues.ToArray()) }
}

function Export-InventoryJson {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Inventory, [Parameter(Mandatory)][string]$Directory)
    $validation = Test-InventoryDocument $Inventory
    if (-not $validation.IsValid) { throw ('Inventário inválido: ' + ($validation.Errors -join ' ')) }
    $json = $Inventory | ConvertTo-Json -Depth 12
    if ($json.Length -gt 2MB) { throw 'Inventário excede o limite de 2 MB.' }
    if ($json -match '(?i)(ntn_|secret_)[a-z0-9]{12,}|Bearer\s+\S+') { throw 'Exportação bloqueada: conteúdo semelhante a credencial.' }
    $directoryPath = [IO.Path]::GetFullPath($Directory)
    [void][IO.Directory]::CreateDirectory($directoryPath)
    $name = 'inventario-{0}-{1}.inventory.json' -f [DateTime]::UtcNow.ToString('yyyyMMddTHHmmssfffZ'), [guid]::NewGuid().ToString('N')
    $path = Join-Path $directoryPath $name
    $bytes = (New-Object Text.UTF8Encoding($false)).GetBytes($json)
    $stream = $null
    try {
        $stream = New-Object IO.FileStream($path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        $stream.Write($bytes, 0, $bytes.Length)
        $stream.Flush()
    } catch {
        if ($null -ne $stream) {
            $stream.Dispose()
            [IO.File]::Delete($path)
        }
        throw 'Não foi possível exportar o inventário. Verifique acesso e espaço no diretório de destino.'
    } finally { if ($null -ne $stream) { $stream.Dispose() } }
    return $path
}

function Import-InventoryJson {
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    $stream=$null
    try {
        $stream=New-Object IO.FileStream([IO.Path]::GetFullPath($Path),[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)
        if ($stream.Length -gt 2MB) { throw 'Size limit' }
        $buffer=New-Object byte[] (2MB+1)
        $length=0
        while ($length -lt $buffer.Length -and ($read=$stream.Read($buffer,$length,$buffer.Length-$length)) -gt 0) { $length+=$read }
        if ($length -gt 2MB) { throw 'Size limit' }
        $encoding=New-Object Text.UTF8Encoding($false,$true)
        $text=$encoding.GetString($buffer,0,$length).TrimStart([char]0xFEFF)
        $inventory=$text | ConvertFrom-Json -ErrorAction Stop
        if (-not (Test-InventoryDocument $inventory).IsValid) { throw 'Invalid contract' }
        [pscustomobject]@{State='Imported';Inventory=$inventory;Message='Inventário importado e validado; revisão de sincronização ainda obrigatória.'}
    } catch { [pscustomobject]@{State='InvalidInventory';Inventory=$null;Message='Arquivo inacessível, JSON UTF-8 inválido, formato incompatível ou dados inconsistentes (limite 2 MB).'} }
    finally { if($stream){$stream.Dispose()} }
}

function New-InventoryReviewState([string]$State,[string]$Message) { [pscustomobject]@{State=$State;Message=$Message} }
function Get-ReviewedInventory($Inventory,[Collections.IDictionary]$Overrides,[bool]$ConfirmReview) {
    if (-not (Test-InventoryDocument $Inventory).IsValid) { return New-InventoryReviewState 'InvalidInventory' 'Inventário fora do contrato v1.' }
    $effective=$Inventory | ConvertTo-Json -Depth 30 | ConvertFrom-Json
    $allowed=@('SerialNumber','Manufacturer','Model','ComputerType','Configuration','Status','Location','CostCenter','Responsible')
    foreach ($key in $Overrides.Keys) {
        $value=$Overrides[$key]
        if ($key -notin $allowed -or $value -isnot [string] -or [string]::IsNullOrWhiteSpace($value) -or $value.Length -gt 20000 -or $value -match '(?i)(ntn_|secret_)[a-z0-9]{12,}|Bearer\s+\S+|[\x00-\x08\x0b\x0c\x0e-\x1f]') { return New-InventoryReviewState 'ValidationError' 'Correção manual inválida ou campo não permitido; campos vazios não apagam valores.' }
        if ($key -in @('Status','Location','CostCenter','Responsible')) { $effective.Manual.$key=$value.Trim() }
        elseif ($key -ne 'SerialNumber') { $effective.Hardware.$key=$value.Trim() }
    }
    if (@($Overrides.Keys | Where-Object {$_ -in @('SerialNumber','Manufacturer','Model','ComputerType','Configuration')}).Count -gt 0 -and -not $ConfirmReview) { return New-InventoryReviewState 'ManualReview' 'Correções de dados automáticos exigem confirmação de conferência física.' }
    if ($Overrides.Contains('SerialNumber') -or $Overrides.Contains('Manufacturer')) {
        $serial=if($Overrides.Contains('SerialNumber')){$Overrides['SerialNumber']}else{$Inventory.Identity.SerialNumber}
        $effective.Identity=Get-AssetIdentity $effective.Hardware.Manufacturer $serial ''
    }
    if (-not $effective.Identity.IsValid) { return New-InventoryReviewState 'InvalidIdentifier' 'Identificação física válida obrigatória antes de sincronizar.' }
    if ($effective.Hardware.ComputerType -notin @('Notebook','Desktop','Netbook')) { return New-InventoryReviewState 'ManualReview' 'Tipo do computador requer identificação manual.' }
    if (-not $effective.Hardware.Manufacturer -or -not $effective.Hardware.Model) { return New-InventoryReviewState 'ValidationError' 'Marca e modelo obrigatórios.' }
    [pscustomobject]@{State='Ready';Inventory=$effective}
}
# ---- fim Inventario.psm1 ----

# ---- início Logs.psm1 ----
function Write-InventoryLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Directory,
        [Parameter(Mandatory)][ValidateSet('Collection','Export','Import','Search','Plan','Cancel','Duplicate','ApiFailure','Create','Update','Verification','Reconciliation')][string]$Event,
        [Parameter(Mandatory)][ValidateSet('Success','Partial','Failed')][string]$Status,
        [ValidateRange(0,10000)][int]$WarningCount = 0,
        [ValidateSet('Coleta','Producao','Homologacao')][string]$Environment='Coleta',
        [string]$DataSourceId=''
    )
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetFullPath($Directory))
    $path = Join-Path $Directory ([DateTime]::UtcNow.ToString('yyyyMMdd') + '.jsonl')
    $entry = [ordered]@{ Timestamp = [DateTimeOffset]::UtcNow.ToString('o'); Event = $Event; Status = $Status; WarningCount = $WarningCount }
    if($Environment -ne 'Coleta'){
        if($DataSourceId){$parsed=[guid]::Empty;if(-not [guid]::TryParse($DataSourceId,[ref]$parsed)){throw 'Data source inválido para o log.'}}
        $entry.Environment=$Environment;$entry.DataSourceId=$DataSourceId
    }
    $line = ($entry | ConvertTo-Json -Compress) + [Environment]::NewLine
    [IO.File]::AppendAllText($path, $line, (New-Object Text.UTF8Encoding($false)))
    return $path
}
# ---- fim Logs.psm1 ----

# ---- início Seguranca.psm1 ----
Add-Type -AssemblyName System.Security

function Get-InventoryEnvironmentDirectory {
    param([ValidateSet('Producao','Homologacao')][string]$Environment='Producao', [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'))
    $root=[IO.Path]::GetFullPath($DataDirectory)
    if($Environment -eq 'Homologacao'){return Join-Path $root 'ambientes\Homologacao'}
    return $root
}

function Get-NotionTokenPath {
    param([ValidateSet('Producao','Homologacao')][string]$Environment='Producao', [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'))
    Join-Path (Get-InventoryEnvironmentDirectory $Environment $DataDirectory) 'seguranca\notion.dpapi'
}

function Get-TokenEntropy {
    param([string]$Environment='Producao',[string]$Purpose='Token')
    $Environment=if($Environment -eq 'Producao'){'Producao'}else{'Homologacao'}
    $Purpose=if($Purpose -eq 'Token'){'Token'}else{'Configuration'}
    $key = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey('SOFTWARE\Microsoft\Cryptography')
    try { $machineId = [string]$key.GetValue('MachineGuid') } finally { if ($key) { $key.Dispose() } }
    if (-not $machineId) { throw 'Não foi possível vincular a credencial à máquina.' }
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $entropy="InventarioTI|v1|$machineId|$sid"
    # Preservar credenciais de produção já armazenadas; outros usos têm vínculo distinto.
    if($Environment -ne 'Producao' -or $Purpose -ne 'Token'){$entropy+="|$Environment|$Purpose"}
    [Text.Encoding]::UTF8.GetBytes($entropy)
}

function Save-NotionToken {
    [CmdletBinding()]
    param([Parameter(Mandatory)][Security.SecureString]$Token,
        [ValidateSet('Producao','Homologacao')][string]$Environment='Producao',
        [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'),
        [string]$Path = (Get-NotionTokenPath $Environment $DataDirectory),
        [ValidateSet('Token','Configuration')][string]$Purpose='Token')
    $limit=if($Purpose -eq 'Token'){512}else{12000}
    if ($Token.Length -eq 0 -or $Token.Length -gt $limit) { throw 'Conteúdo protegido vazio ou acima do limite permitido.' }
    $ptr = [IntPtr]::Zero
    $bytes = $null
    $temporary = ''
    try {
        $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Token)
        $bytes = [Text.Encoding]::UTF8.GetBytes([Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr))
        $protected = [Security.Cryptography.ProtectedData]::Protect($bytes, (Get-TokenEntropy $Environment $Purpose), [Security.Cryptography.DataProtectionScope]::CurrentUser)
        $fullPath = [IO.Path]::GetFullPath($Path)
        $directory = [IO.Path]::GetDirectoryName($fullPath)
        [void][IO.Directory]::CreateDirectory($directory)
        $temporary = Join-Path $directory ([guid]::NewGuid().ToString('N') + '.dpapi')
        [IO.File]::WriteAllBytes($temporary, $protected)
        $acl = New-Object Security.AccessControl.FileSecurity
        $acl.SetAccessRuleProtection($true, $false)
        $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User
        $rule = New-Object Security.AccessControl.FileSystemAccessRule($sid, 'FullControl', 'Allow')
        $acl.AddAccessRule($rule)
        [IO.File]::SetAccessControl($temporary, $acl)
        if ([IO.File]::Exists($fullPath)) { [IO.File]::Replace($temporary, $fullPath, [NullString]::Value) }
        else { [IO.File]::Move($temporary, $fullPath) }
    } catch { throw 'Não foi possível proteger/salvar a credencial. A credencial anterior, se existente, foi preservada.' }
    finally {
        if ($ptr -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }
        if ($bytes) { [Array]::Clear($bytes,0,$bytes.Length) }
        if ($temporary -and [IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
}

function Get-NotionToken {
    [CmdletBinding()]
    param([ValidateSet('Producao','Homologacao')][string]$Environment='Producao',
        [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'),
        [string]$Path = (Get-NotionTokenPath $Environment $DataDirectory),
        [ValidateSet('Token','Configuration')][string]$Purpose='Token')
    $bytes = $null
    try {
        $file = New-Object IO.FileInfo([IO.Path]::GetFullPath($Path))
        if (-not $file.Exists -or $file.Length -gt 16384) { throw 'Invalid credential file' }
        $bytes = [Security.Cryptography.ProtectedData]::Unprotect([IO.File]::ReadAllBytes($file.FullName), (Get-TokenEntropy $Environment $Purpose), [Security.Cryptography.DataProtectionScope]::CurrentUser)
        $text = [Text.Encoding]::UTF8.GetString($bytes)
        $limit=if($Purpose -eq 'Token'){512}else{12000}
        if ([string]::IsNullOrWhiteSpace($text) -or $text.Length -gt $limit) { throw 'Invalid credential' }
        ConvertTo-SecureString $text -AsPlainText -Force
    } catch { throw 'Credencial ausente, corrompida ou indisponível para esta conta/máquina.' }
    finally { if ($bytes) { [Array]::Clear($bytes,0,$bytes.Length) }; $text = $null }
}

function Remove-NotionToken {
    [CmdletBinding()]
    param([ValidateSet('Producao','Homologacao')][string]$Environment='Producao',
        [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'),
        [string]$Path = (Get-NotionTokenPath $Environment $DataDirectory))
    try { [IO.File]::Delete([IO.Path]::GetFullPath($Path)) }
    catch { throw 'Não foi possível remover a credencial armazenada.' }
}
# ---- fim Seguranca.psm1 ----

# ---- início Configuracao.psm1 ----
function Get-NotionProductionPropertyIds {
    @{'ID Patrimonial'='title';Status='%3BU%3Bx';'S/N (Serial Number)'='%3ECun';'Responsável'='G%7DfE';Marca='MIn%3E';Imagens='Ppxt';'Modelo e Especificações'='Uh%5Bk';'Configuração'='U~uC';'Service Tag'='XV%3FI';'Observações'='cHw%3D';CC='eh%7Cd';Tipo='rYLb';'Localização'='yUdx';'Lacre de proteção'='~av%5B'}
}

function Test-NotionEnvironmentConfiguration($Configuration) {
    try {
        if($Configuration.Environment -notin @('Producao','Homologacao') -or $Configuration.Version -cne '2025-09-03'){return $false}
        $db=[guid]::Empty;$ds=[guid]::Empty
        if(-not [guid]::TryParse($Configuration.DatabaseId,[ref]$db) -or -not [guid]::TryParse($Configuration.DataSourceId,[ref]$ds) -or $db -eq [guid]::Empty -or $ds -eq [guid]::Empty -or $db -eq $ds){return $false}
        $prodDb=[guid]'30426f20-6924-8052-b198-d9be73be8655';$prodDs=[guid]'30426f20-6924-80e6-aa7a-000b5a14ac44'
        if($Configuration.Environment -eq 'Producao') {
            if($db -ne $prodDb -or $ds -ne $prodDs){return $false}
        } elseif($db -in @($prodDb,$prodDs) -or $ds -in @($prodDb,$prodDs)){return $false}
        $expected=Get-NotionProductionPropertyIds
        $map=$Configuration.PropertyIds
        if($map -isnot [Collections.IDictionary] -or $map.Count -ne 14){return $false}
        $ids=@()
        foreach($name in $expected.Keys){
            if(-not $map.Contains($name) -or $map[$name] -isnot [string] -or $map[$name] -notmatch '^[A-Za-z0-9%_~!$&()*+,.:;=?@\[\]{}^|<>/-]{1,128}$'){return $false}
            $id=[uri]::UnescapeDataString($map[$name])
            if($id -cin $ids){return $false};$ids+=$id
            if($Configuration.Environment -eq 'Producao' -and $map[$name] -cne $expected[$name]){return $false}
        }
        return $map['ID Patrimonial'] -ceq 'title'
    } catch {return $false}
}

function Get-NotionEnvironmentConfiguration {
    [CmdletBinding()]
    param([ValidateSet('Producao','Homologacao')][string]$Environment='Producao',
        [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'))
    $Environment=if($Environment -eq 'Producao'){'Producao'}else{'Homologacao'}
    $configuration=[pscustomobject]@{Environment=$Environment;DatabaseId='30426f20-6924-8052-b198-d9be73be8655';DataSourceId='30426f20-6924-80e6-aa7a-000b5a14ac44';Version='2025-09-03';PropertyIds=(Get-NotionProductionPropertyIds)}
    if($Environment -eq 'Homologacao'){
        $ptr=[IntPtr]::Zero;$secure=$null
        try {
            $path=Join-Path (Get-InventoryEnvironmentDirectory $Environment $DataDirectory) 'config\destino.dpapi'
            $secure=Get-NotionToken -Environment $Environment -Path $path -Purpose Configuration
            $ptr=[Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
            $stored=[Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr) | ConvertFrom-Json -ErrorAction Stop
            $map=@{};foreach($p in $stored.PropertyIds.PSObject.Properties){$map[$p.Name]=$p.Value}
            $configuration=[pscustomobject]@{Environment=$stored.Environment;DatabaseId=$stored.DatabaseId;DataSourceId=$stored.DataSourceId;Version=$stored.Version;PropertyIds=$map}
            if($configuration.Environment -cne $Environment -or -not (Test-NotionEnvironmentConfiguration $configuration)){throw 'Invalid configuration'}
        } catch {throw 'Homologacao não configurada ou configuração inválida. Configure o destino protegido; não há fallback para produção.'}
        finally {if($ptr -ne [IntPtr]::Zero){[Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr)};if($secure){$secure.Dispose()}}
    }
    return $configuration
}

function Save-NotionEnvironmentConfiguration {
    [CmdletBinding()]
    param([Parameter(Mandatory)][ValidateSet('Homologacao')][string]$Environment,
        [Parameter(Mandatory)][string]$DatabaseId,[Parameter(Mandatory)][string]$DataSourceId,
        [Collections.IDictionary]$PropertyIds=(Get-NotionProductionPropertyIds),
        [string]$DataDirectory=(Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI'))
    $Environment='Homologacao'
    $configuration=[pscustomobject]@{Environment=$Environment;DatabaseId=$DatabaseId;DataSourceId=$DataSourceId;Version='2025-09-03';PropertyIds=$PropertyIds}
    if(-not (Test-NotionEnvironmentConfiguration $configuration)){throw 'Destino inválido: informe GUIDs exclusivos de homologação e o mapa completo das 14 propriedades.'}
    $configuration.DatabaseId=([guid]$DatabaseId).ToString();$configuration.DataSourceId=([guid]$DataSourceId).ToString()
    $path=Join-Path (Get-InventoryEnvironmentDirectory $Environment $DataDirectory) 'config\destino.dpapi'
    $secure=ConvertTo-SecureString ($configuration | ConvertTo-Json -Depth 5 -Compress) -AsPlainText -Force
    try {Save-NotionToken -Token $secure -Environment $Environment -Path $path -Purpose Configuration}
    finally {$secure.Dispose()}
    return $configuration
}
# ---- fim Configuracao.psm1 ----

# ---- início Notion.psm1 ----
$script:TransportTlsLock=New-Object object

function Get-NotionField($Object, [string]$Name, $Default = $null) {
    if ($null -eq $Object) { return $Default }
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return ,$Object[$Name] } }
    elseif ($null -ne $Object.PSObject.Properties[$Name]) { return ,$Object.$Name }
    return ,$Default
}

function New-NotionContext {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][Security.SecureString]$Token,
        [ValidateRange(1,120)][int]$TimeoutSeconds = 30,
        [ValidateRange(0,4)][int]$ReadRetries = 2,
        [switch]$Diagnostic,
        [ValidateSet('Producao','Homologacao')][string]$Environment='Producao',
        [string]$DataDirectory = (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI')
    )
    if ($Token.Length -lt 1 -or $Token.Length -gt 512) { throw 'Credencial temporária inválida.' }
    $configuration=Get-NotionEnvironmentConfiguration -Environment $Environment -DataDirectory $DataDirectory
    [pscustomobject]@{
        Token=$Token; TimeoutSeconds=$TimeoutSeconds; ReadRetries=$ReadRetries; Diagnostic=$Diagnostic.IsPresent
        StorageRoot=[IO.Path]::GetFullPath($DataDirectory)
        DataDirectory=Get-InventoryEnvironmentDirectory $Environment $DataDirectory
        Environment=$configuration.Environment;EnvironmentExplicit=$PSBoundParameters.ContainsKey('Environment')
        PropertyIds=$configuration.PropertyIds
        DataSourceId=$configuration.DataSourceId
        DatabaseId=$configuration.DatabaseId
        Version='2025-09-03'
    }
}

function Test-NotionContextEnvironment($Context) {
    try {
        if(-not (Test-NotionEnvironmentConfiguration $Context)){return $false}
        $expected=Get-NotionEnvironmentConfiguration -Environment $Context.Environment -DataDirectory $Context.StorageRoot
        if($Context.DataDirectory -ne (Get-InventoryEnvironmentDirectory $Context.Environment $Context.StorageRoot) -or $Context.DataSourceId -ne $expected.DataSourceId -or $Context.DatabaseId -ne $expected.DatabaseId){return $false}
        foreach($name in $expected.PropertyIds.Keys){if($Context.PropertyIds[$name] -cne $expected.PropertyIds[$name]){return $false}}
        return $true
    } catch {return $false}
}

function ConvertTo-NotionManufacturer([string]$Manufacturer) {
    $aliases=@{'Dell Inc.'='DELL';'Dell Computer Corporation'='DELL';'Hewlett-Packard'='HP';'HP Inc.'='HP';'LENOVO'='Lenovo';'ASUSTeK COMPUTER INC.'='ASUS';'Acer Incorporated'='Acer';'Positivo Tecnologia SA'='Positivo';'SAMSUNG ELECTRONICS CO., LTD.'='Samsung'}
    $name=$Manufacturer.Trim()
    if($aliases.ContainsKey($name)){return $aliases[$name]}
    return $name
}

function New-NotionWebRequest([string]$Path) {
    [Net.HttpWebRequest]::Create('https://api.notion.com/v1' + $Path)
}

function Send-NotionHttp {
    param($Context, [string]$Method, [string]$Path, $Body)
    $request = $null; $response = $null; $ptr = [IntPtr]::Zero
    $status=0; $headers=@{}; $data=$null; $network=''; $stage='ConfigureRequest'; $failure='None'; $exceptionType=''
    $responseType=''; $characterCount=0; $tlsMode=''; $tlsLocked=$false; $originalTls=$null
    try {
        $request = New-NotionWebRequest $Path
        $request.Method = $Method
        $request.AllowAutoRedirect = $false
        $request.Timeout = $Context.TimeoutSeconds * 1000
        $request.ReadWriteTimeout = $request.Timeout
        $stage='ConfigureTls'
        if($null -ne $request.PSObject.Properties['SslProtocols']) {
            $request.SslProtocols = [Security.Authentication.SslProtocols]::Tls12
            $tlsMode='RequestTls12'
        } else {
            # .NET Framework não tem HttpWebRequest.SslProtocols; restaurar o estado do processo mesmo em falha.
            [Threading.Monitor]::Enter($script:TransportTlsLock);$tlsLocked=$true
            $originalTls=[Net.ServicePointManager]::SecurityProtocol
            [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
            $tlsMode='ScopedProcessTls12'
        }
        $stage='Authenticate'
        $ptr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Context.Token)
        $request.Headers['Authorization'] = 'Bearer ' + [Runtime.InteropServices.Marshal]::PtrToStringBSTR($ptr)
        $request.Headers['Notion-Version'] = '2025-09-03'
        $request.Accept = 'application/json'
        if ($null -ne $Body) {
            $stage='WriteBody'
            $bytes = [Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 50 -Compress))
            $request.ContentType = 'application/json; charset=utf-8'
            $request.ContentLength = $bytes.Length
            $stream = $request.GetRequestStream()
            try { $stream.Write($bytes,0,$bytes.Length) } finally { $stream.Dispose() }
        }
        $stage='GetResponse'
        try { $response = $request.GetResponse() }
        catch [Net.WebException] {
            if ($null -ne $_.Exception.Response) { $response = $_.Exception.Response }
            else { throw }
        }
        $stage='ReadResponse'
        $responseType=$response.GetType().FullName
        $status = [int]$response.StatusCode
        $headers = @{'Retry-After'=$response.Headers['Retry-After']}
        if ($status -ge 200 -and $status -lt 300) {
            $stage='ReadBody'
            $reader = New-Object IO.StreamReader($response.GetResponseStream(), (New-Object Text.UTF8Encoding($false,$true)))
            try {
                $buffer = New-Object char[] 4096
                $text = New-Object Text.StringBuilder
                while (($read = $reader.Read($buffer,0,$buffer.Length)) -gt 0) {
                    if ($text.Length + $read -gt 8MB) { $failure='ResponseTooLarge';throw 'Response too large' }
                    [void]$text.Append($buffer,0,$read)
                }
                $characterCount=$text.Length
                $stage='ParseJson'
                $data = $text.ToString() | ConvertFrom-Json -ErrorAction Stop
            } finally { $reader.Dispose() }
        }
        $stage='Completed'
    } catch [Net.WebException] {
        $exceptionType='System.Net.WebException'
        if($_.Exception.Response){
            $response=$_.Exception.Response;$responseType=$response.GetType().FullName
            $status=[int]$response.StatusCode;$headers=@{'Retry-After'=$response.Headers['Retry-After']}
            $failure='HttpError'
        } else {
            $network=switch($_.Exception.Status.ToString()){'Timeout'{'Timeout'};'NameResolutionFailure'{'DNS'};default{'Offline'}}
            $failure=$network
        }
    } catch {
        $exceptionType=$_.Exception.GetType().FullName
        if($failure -eq 'None'){$failure=switch($stage){'ParseJson'{'InvalidJson'};'ReadBody'{'InvalidBody'};default{'TransportFailure'}}}
        $network=if($stage -in @('ParseJson','ReadBody','ReadResponse')){'InvalidResponse'}else{'TransportError'}
        $data=$null
    }
    finally {
        if ($ptr -ne [IntPtr]::Zero) { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }
        if ($response) { try {$response.Dispose()} catch { } }
        if ($request) { try {$request.Headers.Remove('Authorization'); $request.Abort()} catch { } }
        if($tlsLocked){try{[Net.ServicePointManager]::SecurityProtocol=$originalTls}finally{[Threading.Monitor]::Exit($script:TransportTlsLock)}}
    }
    $result=[pscustomobject]@{StatusCode=$status;Headers=$headers;Data=$data;NetworkError=$network}
    if(Get-NotionField $Context 'Diagnostic' $false){
        $result | Add-Member -NotePropertyName Diagnostics -NotePropertyValue ([pscustomobject][ordered]@{
            Transport='HttpWebRequest';PowerShellVersion=$PSVersionTable.PSVersion.ToString();PSEdition=$PSVersionTable.PSEdition
            RuntimeVersion=[Environment]::Version.ToString();Stage=$stage;Failure=$failure;ExceptionType=$exceptionType
            ResponseType=$responseType;StatusCode=$status;BodyCharacters=$characterCount;TlsMode=$tlsMode
        })
    }
    return $result
}

function Wait-NotionRetry([int]$Seconds) { Start-Sleep -Seconds $Seconds }

function Invoke-NotionRequest {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)][ValidateSet('GET','POST','PATCH')][string]$Method,
        [Parameter(Mandatory)][string]$Path, $Body = $null, [switch]$AllowWrite)
    $uuid = '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}'
    $queryPath = '/data_sources/' + $Context.DataSourceId + '/query'
    $readOnly = ($Method -eq 'GET' -and ($Path -eq ('/data_sources/' + $Context.DataSourceId) -or $Path -match "^/pages/$uuid`$")) -or ($Method -eq 'POST' -and $Path -eq $queryPath)
    $mutation = ($Method -eq 'POST' -and $Path -eq '/pages') -or ($Method -eq 'PATCH' -and $Path -match "^/pages/$uuid`$")
    if (-not ($readOnly -or $mutation) -or -not (Test-NotionContextEnvironment $Context)) { throw 'Rota ou contexto não autorizado.' }
    if($mutation -and -not $Context.EnvironmentExplicit){return [pscustomobject]@{State='EnvironmentRequired';Message='Selecione explicitamente Producao ou Homologacao para gravar.';Data=$null;StatusCode=0;RetryAfterSeconds=0}}
    if ($mutation -and -not $AllowWrite) { return [pscustomobject]@{State='ConfirmationRequired';Message='Escrita exige autorização explícita.';Data=$null;StatusCode=0;RetryAfterSeconds=0} }
    if($Method -eq 'POST' -and $Path -eq '/pages' -and ((Get-NotionField (Get-NotionField $Body 'parent') 'type') -ne 'data_source_id' -or (Get-NotionField (Get-NotionField $Body 'parent') 'data_source_id') -ne $Context.DataSourceId)){
        return [pscustomobject]@{State='EnvironmentMismatch';Message='Parent do cadastro incompatível com o destino selecionado.';Data=$null;StatusCode=0;RetryAfterSeconds=0}
    }
    $attempt = 0
    do {
        $response = Send-NotionHttp $Context $Method $Path $Body
        $code = [int](Get-NotionField $response 'StatusCode' 0)
        $network = [string](Get-NotionField $response 'NetworkError' '')
        $state = switch ($code) {
            400 {'InvalidRequest'}; 401 {'AuthenticationError'}; 403 {'AccessDenied'}; 404 {'NotFound'}; 409 {'Conflict'}; 429 {'RateLimited'}
            default { if ($network -eq 'TransportError') {'TransportError'} elseif ($network -eq 'InvalidResponse') {'InvalidResponse'} elseif ($code -ge 200 -and $code -lt 300) {'Success'} elseif ($code -ge 500) {'Unavailable'} elseif ($network -eq 'Timeout') {'Timeout'} elseif ($network -eq 'DNS') {'DNSFailure'} else {'ConnectionError'} }
        }
        $delay = [int][math]::Min([math]::Pow(2,$attempt),30)
        $retryAfter = [string](Get-NotionField (Get-NotionField $response 'Headers' @{}) 'Retry-After' '')
        $seconds = 0
        if ($retryAfter) {
            if ([int]::TryParse($retryAfter,[ref]$seconds) -and $seconds -ge 0) { $delay=$seconds }
            else { $date=[DateTimeOffset]::MinValue; if ([DateTimeOffset]::TryParse($retryAfter,[ref]$date)) { $delay=[int][math]::Max(0,[math]::Ceiling(($date-[DateTimeOffset]::UtcNow).TotalSeconds)) } }
        }
        $retryable = $code -eq 429 -or $code -ge 500 -or $state -in @('Timeout','DNSFailure','ConnectionError')
        # Não antecipar Retry-After longo: retornar ao operador em vez de bloquear indefinidamente.
        if ($readOnly -and $retryable -and $attempt -lt $Context.ReadRetries -and $delay -le 60) {
            Wait-NotionRetry $delay; $attempt++; continue
        }
        if ($mutation -and (($code -lt 200 -or $code -ge 300) -and $code -notin @(400,401,403,404,409,429) -or $network -eq 'InvalidResponse')) { $state='Uncertain' }
        $data = $null
        if ($state -eq 'Success') {
            $data = Get-NotionField $response 'Data'
            if ($null -eq $data -or $data -isnot [pscustomobject]) { $state = if ($mutation) {'Uncertain'} else {'InvalidResponse'}; $data=$null }
        }
        $result=[pscustomobject]@{State=$state;Message="Notion: $state (HTTP $code).";Data=$data;StatusCode=$code;RetryAfterSeconds=$(if($code -eq 429){$delay}else{0})}
        if(Get-NotionField $Context 'Diagnostic' $false){$result | Add-Member -NotePropertyName Diagnostics -NotePropertyValue (Get-NotionField $response 'Diagnostics')}
        return $result
    } while ($true)
}

function Get-NotionDefinitions {
    param($Context=$null)
    @(
        @('ID Patrimonial','title','title'), @('Status','status','%3BU%3Bx'), @('S/N (Serial Number)','rich_text','%3ECun'),
        @('Responsável','select','G%7DfE'), @('Marca','select','MIn%3E'), @('Imagens','files','Ppxt'),
        @('Modelo e Especificações','select','Uh%5Bk'), @('Configuração','rich_text','U~uC'), @('Service Tag','rich_text','XV%3FI'),
        @('Observações','rich_text','cHw%3D'), @('CC','select','eh%7Cd'), @('Tipo','select','rYLb'), @('Localização','select','yUdx'), @('Lacre de proteção','number','~av%5B')
    ) | ForEach-Object { [pscustomobject]@{Name=$_[0];Type=$_[1];Id=$(if($Context){$Context.PropertyIds[$_[0]]}else{$_[2]})} }
}

function Get-NotionSchema {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context)
    $response = Invoke-NotionRequest $Context GET ('/data_sources/' + $Context.DataSourceId)
    if ($response.State -ne 'Success') { return $response }
    $data = $response.Data
    if ((Get-NotionField $data 'object') -ne 'data_source' -or (Get-NotionField $data 'id') -ne $Context.DataSourceId -or $null -eq (Get-NotionField $data 'properties')) {
        $invalid=[pscustomobject]@{State='InvalidResponse';Message='Resposta de esquema inválida.';StatusCode=$response.StatusCode}
        if(Get-NotionField $Context 'Diagnostic' $false){$invalid | Add-Member -NotePropertyName Diagnostics -NotePropertyValue (Get-NotionField $response 'Diagnostics')}
        return $invalid
    }
    $errors = @(); $options = @{}; $definitions = @(Get-NotionDefinitions $Context); $validated=0
    foreach ($definition in $definitions) {
        $errorsBefore=$errors.Count
        $property = Get-NotionField $data.properties $definition.Name
        $id = [string](Get-NotionField $property 'id' '')
        if ($null -eq $property -or [uri]::UnescapeDataString($id) -cne [uri]::UnescapeDataString($definition.Id) -or (Get-NotionField $property 'name') -cne $definition.Name -or (Get-NotionField $property 'type') -ne $definition.Type) { $errors += "Propriedade incompatível: $($definition.Name) ($($definition.Type))."; continue }
        if ($definition.Type -in @('select','status')) {
            $list = Get-NotionField (Get-NotionField $property $definition.Type) 'options'
            if ($list -isnot [array]) { $errors += "Opções inválidas: $($definition.Name)."; continue }
            $ids=@(); $names=@()
            foreach ($option in $list) {
                $optionId=Get-NotionField $option 'id'; $name=Get-NotionField $option 'name'
                if ($optionId -isnot [string] -or -not $optionId -or $name -isnot [string] -or -not $name -or $optionId -in $ids) { $errors += "Opções inconsistentes: $($definition.Name)." }
                $ids += $optionId; $names += $name
            }
            $options[$definition.Name]=@($list)
        }
        if($errors.Count -eq $errorsBefore){$validated++}
    }
    $result=[pscustomobject]@{State=$(if($errors.Count){'SchemaMismatch'}else{'Ready'});Message=$(if($errors.Count){$errors -join ' '}else{'As 14 propriedades são compatíveis.'});Errors=@($errors);Definitions=$definitions;Options=$options;Data=$data;ValidatedProperties=$validated;StatusCode=$response.StatusCode}
    if(Get-NotionField $Context 'Diagnostic' $false){$result | Add-Member -NotePropertyName Diagnostics -NotePropertyValue (Get-NotionField $response 'Diagnostics')}
    return $result
}

function Test-NotionPage {
    param($Context,$Page)
    $id=[string](Get-NotionField $Page 'id' '')
    $parsed=[guid]::Empty
    if ((Get-NotionField $Page 'object') -ne 'page' -or -not [guid]::TryParse($id,[ref]$parsed) -or $null -eq (Get-NotionField $Page 'properties') -or (Get-NotionField (Get-NotionField $Page 'parent') 'data_source_id') -ne $Context.DataSourceId) { return $false }
    $date=[DateTimeOffset]::MinValue
    if (-not [DateTimeOffset]::TryParse([string](Get-NotionField $Page 'last_edited_time' ''),[ref]$date)) { return $false }
    foreach ($definition in @(Get-NotionDefinitions $Context)) {
        $p=Get-NotionField $Page.properties $definition.Name
        if ($null -eq $p -or [uri]::UnescapeDataString([string](Get-NotionField $p 'id' '')) -cne [uri]::UnescapeDataString($definition.Id) -or (Get-NotionField $p 'type') -ne $definition.Type) { return $false }
        $value=Get-NotionField $p $definition.Type
        if ($definition.Type -in @('title','rich_text','files') -and $value -isnot [array]) { return $false }
        if ($definition.Type -in @('title','rich_text')) {
            foreach ($item in $value) {
                $kind=Get-NotionField $item 'type'
                if ($kind -notin @('text','mention','equation')) { return $false }
                if($kind -eq 'text' -and (Get-NotionField (Get-NotionField $item 'text') 'content') -isnot [string]){return $false}
            }
        }
    }
    return $true
}

function Get-NotionPage {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)][guid]$PageId,[switch]$IncludeInactive)
    $response=Invoke-NotionRequest $Context GET ('/pages/' + $PageId.ToString())
    if ($response.State -ne 'Success') { return $response }
    if (-not (Test-NotionPage $Context $response.Data) -or $response.Data.id -ne $PageId.ToString()) { return [pscustomobject]@{State='InvalidResponse';Message='Página inválida, incompleta ou fora do data source.'} }
    if($IncludeInactive -and ((Get-NotionField $response.Data 'archived') -isnot [bool] -or (Get-NotionField $response.Data 'in_trash') -isnot [bool])){return [pscustomobject]@{State='InvalidResponse';Message='Situação de arquivamento/lixeira não comprovada.'}}
    if (-not $IncludeInactive -and ((Get-NotionField $response.Data 'archived' $false) -or (Get-NotionField $response.Data 'in_trash' $false))) { return [pscustomobject]@{State='ManualReview';Message='Página arquivada ou na lixeira; nenhuma restauração automática.'} }
    [pscustomobject]@{State='Ready';Page=$response.Data}
}

function Get-NotionPages {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context)
    $pages = New-Object Collections.ArrayList
    $cursors = @{}; $cursor=''; $ids=@{}
    do {
        $body=@{page_size=100}; if ($cursor) {$body.start_cursor=$cursor}
        $response=Invoke-NotionRequest $Context POST ('/data_sources/' + $Context.DataSourceId + '/query') $body
        if ($response.State -ne 'Success') { return [pscustomobject]@{State='ConnectionError';Cause=$response.State;Message=$response.Message;Pages=@();StatusCode=$response.StatusCode;AnalyzedRecords=$pages.Count} }
        $data=$response.Data
        if ((Get-NotionField $data 'object') -ne 'list' -or (Get-NotionField $data 'results') -isnot [array] -or (Get-NotionField $data 'has_more') -isnot [bool]) { return [pscustomobject]@{State='ConnectionError';Cause='InvalidResponse';Message='Consulta incompleta ou malformada.';Pages=@();StatusCode=$response.StatusCode;AnalyzedRecords=$pages.Count} }
        foreach ($page in $data.results) {
            if (-not (Test-NotionPage $Context $page)) { return [pscustomobject]@{State='ConnectionError';Cause='InvalidResponse';Message='Consulta retornou página incompleta.';Pages=@();StatusCode=$response.StatusCode;AnalyzedRecords=$pages.Count} }
            if ($ids.ContainsKey($page.id)) { return [pscustomobject]@{State='ConnectionError';Cause='PaginationChanged';Message='Página repetida durante paginação; refazer pesquisa.';Pages=@();StatusCode=$response.StatusCode;AnalyzedRecords=$pages.Count} }
            $ids[$page.id]=$true; [void]$pages.Add($page)
        }
        if (-not $data.has_more) { break }
        $cursor=Get-NotionField $data 'next_cursor'
        if ($cursor -isnot [string] -or -not $cursor -or $cursors.ContainsKey($cursor) -or $cursors.Count -ge 10000) { return [pscustomobject]@{State='ConnectionError';Cause='InvalidResponse';Message='Cursor inválido ou repetido.';Pages=@();StatusCode=$response.StatusCode;AnalyzedRecords=$pages.Count} }
        $cursors[$cursor]=$true
    } while ($true)
    [pscustomobject]@{State='Ready';Pages=@($pages.ToArray());StatusCode=$response.StatusCode}
}

function Get-NotionPropertyText {
    param($Page,[string]$Name)
    $p=Get-NotionField (Get-NotionField $Page 'properties') $Name
    $type=Get-NotionField $p 'type'
    if ($type -in @('select','status')) { return [string](Get-NotionField (Get-NotionField $p $type) 'name' '') }
    $list=Get-NotionField $p $type @()
    return (@($list | ForEach-Object {
        if ((Get-NotionField $_ 'type') -eq 'text') { [string](Get-NotionField (Get-NotionField $_ 'text') 'content' '') }
        else { [string](Get-NotionField $_ 'plain_text' '') }
    }) -join '')
}

function Find-NotionEquipment {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Inventory,[string[]]$RetiredPageIds=@())
    $identity=Get-NotionField $Inventory 'Identity'
    $values=@(@('AssetId','SerialNumber','ServiceTag') | ForEach-Object { $value=Get-NotionField $identity $_ ''; if (Test-AssetIdentifier $value) {ConvertTo-NormalizedIdentifier $value} } | Select-Object -Unique)
    if (-not (Get-NotionField $identity 'IsValid' $false) -or $values.Count -eq 0) { return [pscustomobject]@{State='InvalidIdentifier';Message='Identificação física válida obrigatória.';Matches=@();Candidates=@()} }
    $query=Get-NotionPages $Context
    if ($query.State -ne 'Ready') { $query | Add-Member -NotePropertyName SearchedIdentifier -NotePropertyValue $identity.AssetId; return $query }
    $matches=@();$candidates=@();$conflicts=@();$conflictDetails=@()
    foreach ($page in $query.Pages) {
        # O histórico só retira da correspondência páginas atualmente inativas.
        if($page.id -in $RetiredPageIds -and (((Get-NotionField $page 'archived') -is [bool] -and (Get-NotionField $page 'archived') -eq $true) -or ((Get-NotionField $page 'in_trash') -is [bool] -and (Get-NotionField $page 'in_trash') -eq $true))){continue}
        $fields=@{}
        foreach ($name in @('ID Patrimonial','S/N (Serial Number)','Service Tag')) {
            $value=Get-NotionPropertyText $page $name
            if (Test-AssetIdentifier $value) { $fields[$name]=ConvertTo-NormalizedIdentifier $value }
        }
        $matching=@($fields.Keys | Where-Object {$fields[$_] -in $values})
        if ($matching.Count -gt 0) {
            $matches += $page
            $wrong=@(@('S/N (Serial Number)','Service Tag') | Where-Object {$fields.ContainsKey($_) -and $fields[$_] -notin $values})
            $type=Get-NotionPropertyText $page 'Tipo'
            if ($wrong.Count -gt 0 -or ($type -and $type -ne $Inventory.Hardware.ComputerType) -or (Get-NotionField $page 'archived' $false) -or (Get-NotionField $page 'in_trash' $false)) {
                $conflicts += $page.id
                if($wrong.Count){$conflictDetails+=('Identificadores divergentes: '+$page.id)}
                if($type -and $type -ne $Inventory.Hardware.ComputerType){$conflictDetails+=('Tipo incompatível: '+$page.id)}
                if((Get-NotionField $page 'archived' $false) -or (Get-NotionField $page 'in_trash' $false)){$conflictDetails+=('Registro arquivado/na lixeira: '+$page.id)}
            }
        } elseif (-not $fields.ContainsKey('S/N (Serial Number)') -and -not $fields.ContainsKey('Service Tag') -and -not (Get-NotionField $page 'archived' $false) -and -not (Get-NotionField $page 'in_trash' $false)) {
            $type=(Get-NotionPropertyText $page 'Tipo').Trim()
            $proposedType=([string]$Inventory.Hardware.ComputerType).Trim()
            if ($type -and $proposedType -and $type -ne $proposedType) { continue }
            $score=0
            $hardwareMismatch=$false
            foreach ($pair in @(@('Marca',$Inventory.Hardware.Manufacturer),@('Modelo e Especificações',$Inventory.Hardware.Model))) {
                $existing=(Get-NotionPropertyText $page $pair[0]).Trim();$proposed=([string]$pair[1]).Trim()
                if($pair[0] -eq 'Marca'){$existing=ConvertTo-NotionManufacturer $existing;$proposed=ConvertTo-NotionManufacturer $proposed}
                if ($existing -and $proposed -and $existing -ne $proposed) { $hardwareMismatch=$true }
                if ($proposed -and $existing -eq $proposed) { $score++ }
            }
            # Pessoa e local apenas ordenam hardware compativel; nunca estabelecem identidade.
            if ($hardwareMismatch -or $score -eq 0) { continue }
            foreach ($pair in @(@('Responsável',$Inventory.Manual.Responsible),@('Localização',$Inventory.Manual.Location))) {
                $existing=(Get-NotionPropertyText $page $pair[0]).Trim();$proposed=([string]$pair[1]).Trim()
                if ($proposed -and $existing -eq $proposed) { $score++ }
            }
            $candidates += [pscustomobject]@{PageId=$page.id;AssetId=(Get-NotionPropertyText $page 'ID Patrimonial');Type=$type;Manufacturer=(Get-NotionPropertyText $page 'Marca');Model=(Get-NotionPropertyText $page 'Modelo e Especificações');Responsible=(Get-NotionPropertyText $page 'Responsável');Location=(Get-NotionPropertyText $page 'Localização');Reason='Marca/modelo compatíveis; sem serial/tag';Score=$score}
        }
    }
    # Exatos e seus conflitos prevalecem sobre qualquer sugestao legada.
    if ($matches.Count -gt 0) { $candidates=@() }
    $state=if($conflicts.Count){'Conflict'}elseif($matches.Count -gt 1){'Duplicate'}elseif($matches.Count -eq 1){'Existing'}elseif($candidates.Count){'ManualReview'}else{'New'}
    if($state -eq 'Duplicate'){$conflictDetails+=('Múltiplos registros correspondentes: '+(@($matches | ForEach-Object {$_.id}) -join ', '))}
    if ($state -eq 'Existing' -and -not (Get-NotionPropertyText $matches[0] 'Tipo')) { $state='ManualReview' }
    [pscustomobject]@{State=$state;Message="Identificação: $state.";Matches=@($matches);Candidates=@($candidates | Sort-Object Score -Descending);Pages=@($query.Pages);AnalyzedRecords=$query.Pages.Count;MatchCount=$matches.Count;StatusCode=$query.StatusCode;Conflicts=@($conflictDetails);SearchedIdentifier=$identity.AssetId}
}
# ---- fim Notion.psm1 ----

# ---- início Responsavel.psm1 ----
function ConvertTo-ResponsibleComparisonName {
    [CmdletBinding()]
    param([AllowNull()][string]$Value)
    if([string]::IsNullOrWhiteSpace($Value) -or $Value.Length -gt 512 -or $Value -match '[\x00-\x1f]'){return ''}
    $name=($Value.Trim() -split '\\')[-1]
    if($name.Contains('@')){
        $parts=$name.Split('@')
        if($parts.Count -ne 2 -or -not $parts[0] -or -not $parts[1]){return ''}
        $name=$parts[0]
    }
    $name=$name.Normalize([Text.NormalizationForm]::FormD) -replace '\p{M}',''
    $name=$name -replace '[^\p{L}\p{Nd}]+',' '
    return (($name -replace '\s+',' ').Trim().ToLowerInvariant())
}

function Get-ResponsibleField($Object,[string]$Name,$Default=$null) {
    if($null -eq $Object){return ,$Default}
    if($Object -is [Collections.IDictionary]){if($Object.Contains($Name)){return ,$Object[$Name]}}
    elseif($Object.PSObject.Properties[$Name]){return ,$Object.$Name}
    return ,$Default
}

function Get-ResponsibleIdentification {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Inventory,[Parameter(Mandatory)][AllowEmptyCollection()][array]$Options,
        [string]$ConfigurationPath=(Join-Path (Split-Path $PSScriptRoot -Parent) 'config\responsaveis.json'))
    $result=[pscustomobject]@{State='UnknownUser';IdentifiedName='';OptionId='';CurrentName='';SelectedName='';Action='Manual';Origin='WindowsUser';IdentificationOrigin='WindowsUser';Reason='Não foi possível identificar automaticamente o responsável. Selecione o colaborador.'}
    $account=Get-ResponsibleField $Inventory 'LoggedOnUser' ''
    if($account -isnot [string]){return $result}
    $metadata=Get-ResponsibleField $Inventory 'InteractiveUser'
    if($metadata -and ((Get-ResponsibleField $metadata 'State') -ne 'Resolved' -or (Get-ResponsibleField $metadata 'Account') -cne $account)){
        if((Get-ResponsibleField $metadata 'State') -eq 'Ambiguous'){$result.State='Ambiguous'}
        return $result
    }
    $keys=@(ConvertTo-ResponsibleComparisonName $account)
    if(-not $keys[0]){return $result}
    $display=Get-ResponsibleField $metadata 'DisplayName' ''
    if($display -is [string] -and $display){$keys+=ConvertTo-ResponsibleComparisonName $display}
    $keys=@($keys | Where-Object {$_} | Select-Object -Unique)
    try{
        if(-not $PSBoundParameters.ContainsKey('ConfigurationPath') -and (Get-Variable -Name InventarioEmbeddedResponsaveisJson -Scope Script -ErrorAction SilentlyContinue) -and $script:InventarioEmbeddedResponsaveisJson){$configurationText=[string]$script:InventarioEmbeddedResponsaveisJson}
        else{
            $file=New-Object IO.FileInfo([IO.Path]::GetFullPath($ConfigurationPath))
            if(-not $file.Exists -or $file.Length -gt 32768){throw 'Configuração indisponível.'}
            $configurationText=[IO.File]::ReadAllText($file.FullName,(New-Object Text.UTF8Encoding($false,$true)))
        }
        $configuration=$configurationText | ConvertFrom-Json -ErrorAction Stop
        $fields=@($configuration.PSObject.Properties.Name)
        if($fields.Count -ne 4 -or @($fields | Where-Object {$_ -notin @('schemaVersion','genericNames','genericWords','genericPrefixes')}).Count -or $configuration.schemaVersion -isnot [int] -or $configuration.schemaVersion -ne 1){throw 'Configuração inválida.'}
        $lists=@{}
        foreach($field in @('genericNames','genericWords','genericPrefixes')){
            $values=$configuration.$field
            if($values -isnot [array] -or $values.Count -gt 256){throw 'Lista inválida.'}
            $lists[$field]=@(foreach($value in $values){if($value -isnot [string] -or $value.Length -gt 256 -or -not (ConvertTo-ResponsibleComparisonName $value)){throw 'Conta genérica inválida.'};ConvertTo-ResponsibleComparisonName $value})
        }
        foreach($key in $keys){
            if($lists.genericNames -contains $key -or @($key.Split(' ') | Where-Object {$lists.genericWords -contains $_}).Count){$result.State='GenericUser';return $result}
            foreach($prefix in $lists.genericPrefixes){if($key -match ('^'+[regex]::Escape($prefix)+'\d+$')){$result.State='GenericUser';return $result}}
        }
    }catch{$result.State='InvalidConfiguration';$result.Reason='A lista de contas genéricas está inválida ou indisponível. Selecione o responsável manualmente.';return $result}
    $matches=@(foreach($option in $Options){
        $name=Get-ResponsibleField $option 'name' '';$id=Get-ResponsibleField $option 'id' ''
        if($name -isnot [string] -or $id -isnot [string] -or -not $id -or $id.Length -gt 512){continue}
        if($keys -contains (ConvertTo-ResponsibleComparisonName $name)){$option}
    })
    if($matches.Count -eq 0){$result.State='NotFound';return $result}
    if($matches.Count -ne 1){$result.State='Ambiguous';return $result}
    if(@($Options | Where-Object {(Get-ResponsibleField $_ 'id' '') -ceq [string]$matches[0].id}).Count -ne 1){$result.State='Ambiguous';return $result}
    $result.State='Matched';$result.IdentifiedName=[string]$matches[0].name;$result.OptionId=[string]$matches[0].id
    $result.Reason='Responsável identificado automaticamente pelo usuário do Windows'
    return $result
}
# ---- fim Responsavel.psm1 ----

# ---- início Saida.psm1 ----
function Protect-SummaryText($Value) {
    if($null -eq $Value){return ''}
    $text=[string]$Value
    $text=$text -replace '(?i)\b(?:https?|file)://[^\s<>"'']+', '[URL omitida]'
    $text=$text -replace '(?i)\b(?:Proxy-Authorization|Authorization)\s*[:=]\s*[^\r\n|]+', '[credencial omitida]'
    $text=$text -replace '(?i)\bBearer\s+\S+', '[credencial omitida]'
    $text=$text -replace '(?i)\b(?:ntn_|secret_)[a-z0-9_-]+', '[credencial omitida]'
    return $text
}

function ConvertTo-InventorySummary {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Result,[Parameter(Mandatory)][string]$Action,$Inventory=$null,$Plan=$null,$Context=$null)
    $state=[string](Get-NotionField $Result 'State' '')
    $summary=[ordered]@{
        State=Protect-SummaryText $state
        Message=Protect-SummaryText (Get-NotionField $Result 'Message' '')
    }
    $environment=Get-NotionField $Context 'Environment' (Get-NotionField $Plan 'Environment')
    if($environment){$summary.Environment=Protect-SummaryText $environment;$summary.DataSourceId=Protect-SummaryText (Get-NotionField $Context 'DataSourceId' (Get-NotionField $Plan 'DataSourceId'))}
    $status=Get-NotionField $Result 'StatusCode'
    if($null -eq $status -and $state -in @('Ready','NoChanges','DryRun','Cancelled')){$status=Get-NotionField $Plan 'StatusCode'}
    if($null -ne $status){$summary.StatusCode=[int]$status}
    if($Action -eq 'Esquema'){
        $summary.ValidatedProperties=[int](Get-NotionField $Result 'ValidatedProperties' 0)
        $summary.Compatible=if($state -eq 'Ready'){$true}elseif($state -eq 'SchemaMismatch'){$false}else{$null}
        $summary.Inconsistencies=@(foreach($errorText in (Get-NotionField $Result 'Errors' @())){Protect-SummaryText $errorText})
    } else {
        $effective=Get-NotionField $Plan 'EffectiveInventory' (Get-NotionField $Result 'EffectiveInventory' $Inventory)
        $identifier=Get-NotionField $Result 'SearchedIdentifier' (Get-NotionField $Plan 'SearchedIdentifier' (Get-NotionField $Plan 'AssetId' (Get-NotionField (Get-NotionField $effective 'Identity') 'AssetId' '')))
        $summary.SearchedIdentifier=Protect-SummaryText $identifier
        $summary.AnalyzedRecords=Get-NotionField $Result 'AnalyzedRecords' (Get-NotionField $Plan 'AnalyzedRecords')
        $summary.MatchCount=Get-NotionField $Result 'MatchCount' (Get-NotionField $Plan 'MatchCount')
        $page=Get-NotionField $Plan 'BasePage' (Get-NotionField $Result 'BasePage')
        $matches=Get-NotionField $Result 'Matches' @()
        if($matches.Count -eq 1){$page=$matches[0]}
        $beforePage=$page
        $verifiedPage=if($state -eq 'Completed'){Get-NotionField $Result 'VerifiedPage'}else{$null}
        if($verifiedPage){$page=$verifiedPage}
        $summary.ValuesSource=if($verifiedPage){'Verified'}elseif($state -eq 'Completed'){'Unavailable'}elseif($page){'Current'}else{'Planned'}
        $summary.PageId=Protect-SummaryText (Get-NotionField $Result 'PageId' (Get-NotionField $page 'id' (Get-NotionField $Plan 'PageId' '')))
        $fields=@(
            @('AssetId','ID Patrimonial','Identity','AssetId'),@('SerialNumber','S/N (Serial Number)','Identity','SerialNumber'),
            @('ServiceTag','Service Tag','Identity','ServiceTag'),@('Manufacturer','Marca','Hardware','Manufacturer'),
            @('Model','Modelo e Especificações','Hardware','Model'),@('ComputerType','Tipo','Hardware','ComputerType'),
            @('Status','Status','Manual','Status'),@('Location','Localização','Manual','Location'),
            @('CostCenter','CC','Manual','CostCenter'),@('Responsible','Responsável','Manual','Responsible'),
            @('Configuration','Configuração','Hardware','Configuration')
        )
        foreach($field in $fields){
            $value=if($verifiedPage){Get-NotionPropertyText $verifiedPage $field[1]}elseif($state -eq 'Completed'){''}elseif($page){Get-NotionPropertyText $page $field[1]}else{Get-NotionField (Get-NotionField $effective $field[2]) $field[3] ''}
            $summary[$field[0]]=Protect-SummaryText $value
        }
        if($Plan){
            $previous=[ordered]@{};$planned=[ordered]@{};$verified=[ordered]@{}
            foreach($field in $fields){
                $previous[$field[0]]=if($beforePage){Protect-SummaryText (Get-NotionPropertyText $beforePage $field[1])}else{''}
                $planned[$field[0]]=Protect-SummaryText (Get-NotionField (Get-NotionField $effective $field[2]) $field[3] '')
                if($verifiedPage){$verified[$field[0]]=Protect-SummaryText (Get-NotionPropertyText $verifiedPage $field[1])}
            }
            $summary.PreviousValues=[pscustomobject]$previous;$summary.PlannedValues=[pscustomobject]$planned;$summary.VerifiedValues=[pscustomobject]$verified
        }
        foreach($name in @('VerifiedAt','BackupPath','JournalPath')){$value=Get-NotionField $Result $name;if($value){$summary[$name]=Protect-SummaryText $value}}
        $operation=Get-NotionField $Plan 'Operation' (Get-NotionField $Result 'Operation')
        if($operation){$summary.Operation=Protect-SummaryText $operation}
        $changes=Get-NotionField $Result 'Changes' (Get-NotionField $Plan 'Changes' @())
        $summary.Changes=@(foreach($change in $changes){
            [pscustomobject][ordered]@{
                Property=Protect-SummaryText (Get-NotionField $change 'Property' '')
                Before=Protect-SummaryText (Get-NotionField $change 'Before' '')
                After=Protect-SummaryText (Get-NotionField $change 'After' '')
                Origin=Protect-SummaryText (Get-NotionField $change 'Origin' '')
                ChangeType=Protect-SummaryText (Get-NotionField $change 'ChangeType' '')
            }
        })
        $conflicts=Get-NotionField $Result 'Conflicts' @()
        $summary.Conflicts=@(foreach($conflict in $conflicts){Protect-SummaryText $conflict})
        if($state -in @('Conflict','Duplicate') -and $summary.Conflicts.Count -eq 0){$summary.Conflicts=@($summary.Message)}
        $summary.Pending=@(foreach($pending in (Get-NotionField $Result 'PendingOptions' @())){
            [pscustomobject]@{Property=Protect-SummaryText (Get-NotionField $pending 'Property' '');Value=Protect-SummaryText (Get-NotionField $pending 'Value' '');Reason=Protect-SummaryText (Get-NotionField $pending 'Reason' '')}
        })
        foreach($candidate in (Get-NotionField $Result 'Candidates' @())){
            $summary.Pending+= [pscustomobject]@{PageId=Protect-SummaryText (Get-NotionField $candidate 'PageId' '');AssetId=Protect-SummaryText (Get-NotionField $candidate 'AssetId' '');Reason='LegacyCandidate'}
        }
        if($summary.Pending.Count -eq 0 -and $state -in @('ManualReview','InvalidIdentifier','ValidationError','InvalidInventory','Blocked','SchemaMismatch')){
            $summary.Pending=@($summary.Message)
        }
        $preserved=Get-NotionField $Plan 'PreservedProperties' @()
        foreach($name in $preserved){$summary.Pending+=[pscustomobject]@{Property=Protect-SummaryText $name;Reason='PreservedIncompleteCollection'}}
    }
    $diagnostics=Get-NotionField $Result 'Diagnostics'
    if($diagnostics){
        $safe=[ordered]@{}
        foreach($name in @('Transport','PowerShellVersion','PSEdition','RuntimeVersion','Stage','Failure','ExceptionType','ResponseType','StatusCode','BodyCharacters','TlsMode')){
            $value=Get-NotionField $diagnostics $name
            if($null -ne $value){$safe[$name]=if($value -is [ValueType]){$value}else{Protect-SummaryText $value}}
        }
        $summary.Diagnostics=[pscustomobject]$safe
    }
    return [pscustomobject]$summary
}
# ---- fim Saida.psm1 ----

# ---- início Zeev.psm1 ----
# Centro de custo (CC) pelo Zeev. Somente leitura: GET /api/2/users e GET /api/2/users/{id}/positions.
# Nenhuma falha do Zeev pode interromper a sincronização do inventário.

$script:ZeevUsersCache = $null
$script:ZeevUsersCacheKey = ''

function Get-ZeevField($Object, [string]$Name, $Default = $null) {
    if ($null -eq $Object) { return ,$Default }
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return ,$Object[$Name] } }
    elseif ($Object -is [array]) { return ,$Default }
    elseif ($null -ne $Object.PSObject.Properties[$Name]) { return ,$Object.$Name }
    return ,$Default
}

function ConvertTo-CostCenterKey([AllowNull()][string]$Value) {
    if ([string]::IsNullOrWhiteSpace($Value) -or $Value.Length -gt 512) { return '' }
    $name = $Value.Normalize([Text.NormalizationForm]::FormD) -replace '\p{M}',''
    $name = $name -replace '[^\p{L}\p{Nd}&]+',' '
    return (($name -replace '\s+',' ').Trim().ToLowerInvariant())
}

function Get-ZeevConfigurationDirectory {
    if ($PSScriptRoot) { return (Split-Path $PSScriptRoot -Parent) }
    return (Get-Location).Path
}

function Read-ZeevJsonText([string]$Path, [int]$Limit = 65536) {
    $file = New-Object IO.FileInfo([IO.Path]::GetFullPath($Path))
    if (-not $file.Exists -or $file.Length -gt $Limit) { throw 'Arquivo ausente ou acima do limite.' }
    return [IO.File]::ReadAllText($file.FullName, (New-Object Text.UTF8Encoding($false, $true)))
}

function Get-CostCenterConfiguration {
    [CmdletBinding()]
    param([string]$Path = '')
    try {
        $text = $null
        if (-not $Path -and (Get-Variable -Name InventarioEmbeddedCostCentersJson -Scope Script -ErrorAction SilentlyContinue) -and $script:InventarioEmbeddedCostCentersJson) { $text = [string]$script:InventarioEmbeddedCostCentersJson }
        else {
            if (-not $Path) { $Path = Join-Path (Get-ZeevConfigurationDirectory) 'config\centros-de-custo.json' }
            $text = Read-ZeevJsonText $Path
        }
        $document = $text | ConvertFrom-Json -ErrorAction Stop
        if ((Get-ZeevField $document 'schemaVersion') -isnot [int] -or $document.schemaVersion -ne 1) { throw 'Versão inválida.' }
        $centers = @(Get-ZeevField $document 'costCenters' @()); if ($centers.Count -eq 1 -and $centers[0] -is [array]) { $centers = @($centers[0]) }
        if ($centers.Count -lt 1 -or $centers.Count -gt 1000) { throw 'Lista inválida.' }
        $byCode = [ordered]@{}; $lookup = @{}
        foreach ($center in $centers) {
            $code = [string](Get-ZeevField $center 'code' ''); $name = [string](Get-ZeevField $center 'name' '')
            if ($code -notmatch '^\d{1,6}$' -or -not $name -or $byCode.Contains($code)) { throw 'Centro de custo inválido.' }
            $byCode[$code] = $name
            $key = ConvertTo-CostCenterKey $name
            if ($key) { if ($lookup.ContainsKey($key) -and $lookup[$key] -ne $code) { $lookup[$key] = '' } else { $lookup[$key] = $code } }
        }
        $aliases = Get-ZeevField $document 'aliases'
        if ($aliases) {
            foreach ($property in $aliases.PSObject.Properties) {
                $code = [string]$property.Value
                if (-not $byCode.Contains($code)) { throw 'Apelido aponta para centro de custo inexistente.' }
                $key = ConvertTo-CostCenterKey $property.Name
                if ($key) { $lookup[$key] = $code }
            }
        }
        $overrides = @{}
        $overrideObject = Get-ZeevField $document 'userOverrides'
        if ($overrideObject) {
            foreach ($property in $overrideObject.PSObject.Properties) {
                $code = [string]$property.Value
                if (-not $byCode.Contains($code)) { throw 'Exceção aponta para centro de custo inexistente.' }
                $overrides[$property.Name.Trim().ToLowerInvariant()] = $code
            }
        }
        $suffixes = @('24')
        $configuredSuffixes = Get-ZeevField $document 'ignoredTeamSuffixes'
        if ($configuredSuffixes -is [array]) { $suffixes = @(foreach ($s in $configuredSuffixes) { if ([string]$s -match '^\d{1,6}$') { [string]$s } }) }
        return [pscustomobject]@{ State='Ready'; ByCode=$byCode; Lookup=$lookup; Overrides=$overrides; IgnoredSuffixes=$suffixes }
    } catch {
        return [pscustomobject]@{ State='InvalidConfiguration'; Message='Tabela de centros de custo ausente ou inválida.' }
    }
}

function Get-ZeevConfiguration {
    [CmdletBinding()]
    param([string]$Path = '', [string]$BaseUrl = '', [string]$Token = '')
    $result = [pscustomobject]@{ State='Unconfigured'; BaseUrl=''; Token=$null; Message='Zeev não configurado; o CC não será consultado.' }
    try {
        $url = ''; $secret = ''
        if ($BaseUrl -or $Token) { $url = $BaseUrl; $secret = $Token }
        elseif ($env:INVENTARIOTI_ZEEV_BASE_URL -or $env:INVENTARIOTI_ZEEV_TOKEN) { $url = [string]$env:INVENTARIOTI_ZEEV_BASE_URL; $secret = [string]$env:INVENTARIOTI_ZEEV_TOKEN }
        else {
            $text = $null
            if (-not $Path -and (Get-Variable -Name InventarioEmbeddedZeevPrivateJson -Scope Script -ErrorAction SilentlyContinue) -and $script:InventarioEmbeddedZeevPrivateJson) { $text = [string]$script:InventarioEmbeddedZeevPrivateJson }
            else {
                if (-not $Path) { $Path = Join-Path (Get-ZeevConfigurationDirectory) 'config\zeev.private.json' }
                if ([IO.File]::Exists($Path)) { $text = Read-ZeevJsonText $Path 8192 }
            }
            if ($text) {
                $document = $text | ConvertFrom-Json -ErrorAction Stop
                $url = [string](Get-ZeevField $document 'baseUrl' ''); $secret = [string](Get-ZeevField $document 'token' '')
            }
        }
        $url = ([string]$url).Trim().TrimEnd('/'); $secret = ([string]$secret).Trim()
        if (-not $url -or -not $secret) { return $result }
        $uri = $null
        if (-not [uri]::TryCreate($url, [UriKind]::Absolute, [ref]$uri) -or $uri.Scheme -ne 'https' -or $uri.UserInfo -or $uri.Query -or $uri.Fragment) { $result.State='InvalidConfiguration'; $result.Message='URL do Zeev inválida; use HTTPS.'; return $result }
        if ($secret.Length -gt 4096 -or $secret -match '[\s\x00-\x1f]') { $result.State='InvalidConfiguration'; $result.Message='Token do Zeev inválido.'; return $result }
        $result.State='Configured'; $result.BaseUrl=$uri.GetLeftPart([UriPartial]::Path).TrimEnd('/'); $result.Token=$secret; $result.Message='Zeev configurado.'
        return $result
    } catch {
        $result.State='InvalidConfiguration'; $result.Message='Configuração privada do Zeev inválida.'
        return $result
    }
}

function Invoke-ZeevGet {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Configuration, [Parameter(Mandatory)][string]$Path, [ValidateRange(1,120)][int]$TimeoutSeconds = 30)
    $request = $null; $response = $null
    try {
        $request = [Net.HttpWebRequest]::Create($Configuration.BaseUrl + $Path)
        $request.Method = 'GET'
        $request.AllowAutoRedirect = $false
        $request.Timeout = $TimeoutSeconds * 1000
        $request.ReadWriteTimeout = $request.Timeout
        if ($null -ne $request.PSObject.Properties['SslProtocols']) { $request.SslProtocols = [Security.Authentication.SslProtocols]::Tls12 }
        else { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 }
        $request.Headers['Authorization'] = 'Bearer ' + $Configuration.Token
        $request.Accept = 'application/json'
        try { $response = $request.GetResponse() }
        catch [Net.WebException] { if ($null -ne $_.Exception.Response) { $response = $_.Exception.Response } else { return [pscustomobject]@{ State='ConnectionError'; StatusCode=0; Data=$null } } }
        $status = [int]$response.StatusCode
        if ($status -lt 200 -or $status -ge 300) { return [pscustomobject]@{ State=$(if ($status -in @(401,403)) {'AuthenticationError'} else {'HttpError'}); StatusCode=$status; Data=$null } }
        $reader = New-Object IO.StreamReader($response.GetResponseStream(), (New-Object Text.UTF8Encoding($false, $true)))
        try {
            $text = New-Object Text.StringBuilder
            $buffer = New-Object char[] 4096
            while (($read = $reader.Read($buffer, 0, $buffer.Length)) -gt 0) {
                if ($text.Length + $read -gt 16MB) { return [pscustomobject]@{ State='InvalidResponse'; StatusCode=$status; Data=$null } }
                [void]$text.Append($buffer, 0, $read)
            }
        } finally { $reader.Dispose() }
        $data = $text.ToString() | ConvertFrom-Json -ErrorAction Stop
        return [pscustomobject]@{ State='Success'; StatusCode=$status; Data=$data }
    } catch {
        return [pscustomobject]@{ State='InvalidResponse'; StatusCode=0; Data=$null }
    } finally {
        if ($response) { $response.Dispose() }
        if ($request) { $request.Headers['Authorization'] = $null }
    }
}

function Get-ZeevUsers {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Configuration)
    if ($null -ne $script:ZeevUsersCache -and $script:ZeevUsersCacheKey -ceq $Configuration.BaseUrl) { return [pscustomobject]@{ State='Success'; Users=$script:ZeevUsersCache } }
    $response = Invoke-ZeevGet $Configuration '/api/2/users'
    if ($response.State -ne 'Success') { return [pscustomobject]@{ State=$response.State; Users=@() } }
    $data = $response.Data
    if ($data -isnot [array]) {
        $inner = Get-ZeevField $data 'data'
        if ($inner -is [array]) { $data = $inner } 
    }
    if ($null -eq $data) { return [pscustomobject]@{ State='InvalidResponse'; Users=@() } }
    $users = @($data | Where-Object { $null -ne $_ })
    $script:ZeevUsersCache = $users; $script:ZeevUsersCacheKey = $Configuration.BaseUrl
    return [pscustomobject]@{ State='Success'; Users=$users }
}

function ConvertTo-ZeevAccountName([AllowNull()][string]$Account) {
    if ([string]::IsNullOrWhiteSpace($Account)) { return '' }
    $name = ($Account.Trim() -split '\\')[-1]
    if ($name.Contains('@')) { $name = $name.Split('@')[0] }
    return $name.Trim().ToLowerInvariant()
}

function Find-ZeevUser {
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowEmptyCollection()][array]$Users, [AllowNull()][string]$Account, [AllowNull()][string]$DisplayName = '')
    $username = ConvertTo-ZeevAccountName $Account
    if (-not $username) { return [pscustomobject]@{ State='UnknownUser'; User=$null; Match='' } }
    $exact = @($Users | Where-Object { ([string](Get-ZeevField $_ 'username' '')).Trim().ToLowerInvariant() -ceq $username })
    $active = @($exact | Where-Object { (Get-ZeevField $_ 'isActive' $true) -eq $true })
    if ($active.Count -ge 1) { $exact = $active }
    if ($exact.Count -eq 1) { return [pscustomobject]@{ State='Matched'; User=$exact[0]; Match='Username' } }
    if ($exact.Count -gt 1) { return [pscustomobject]@{ State='Ambiguous'; User=$null; Match='Username' } }
    $keys = @(ConvertTo-ResponsibleComparisonName $username) + @(ConvertTo-ResponsibleComparisonName $DisplayName)
    $keys = @($keys | Where-Object { $_ } | Select-Object -Unique)
    $byName = @($Users | Where-Object { $keys -contains (ConvertTo-ResponsibleComparisonName ([string](Get-ZeevField $_ 'name' ''))) })
    $activeNames = @($byName | Where-Object { (Get-ZeevField $_ 'isActive' $true) -eq $true })
    if ($activeNames.Count -ge 1) { $byName = $activeNames }
    if ($byName.Count -eq 1) { return [pscustomobject]@{ State='Matched'; User=$byName[0]; Match='Name' } }
    if ($byName.Count -gt 1) { return [pscustomobject]@{ State='Ambiguous'; User=$null; Match='Name' } }
    return [pscustomobject]@{ State='NotFound'; User=$null; Match='' }
}

function Get-ZeevUserTeams {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Configuration, [Parameter(Mandatory)]$UserId)
    $id = [string]$UserId
    if ($id -notmatch '^\d{1,12}$') { return [pscustomobject]@{ State='InvalidResponse'; Teams=@() } }
    $response = Invoke-ZeevGet $Configuration ('/api/2/users/' + $id + '/positions')
    if ($response.State -ne 'Success') { return [pscustomobject]@{ State=$response.State; Teams=@() } }
    $data = $response.Data
    if ($data -isnot [array]) { $inner = Get-ZeevField $data 'data'; if ($inner -is [array]) { $data = $inner } }
    if ($null -eq $data) { return [pscustomobject]@{ State='Success'; Teams=@() } }
    $teams = New-Object Collections.ArrayList; $seen = @{}
    foreach ($row in @($data)) {
        $team = Get-ZeevField $row 'team'
        if ($null -eq $team) { continue }
        $name = [string](Get-ZeevField $team 'name' '')
        if (-not $name) { continue }
        $key = [string](Get-ZeevField $team 'id' $name)
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        [void]$teams.Add([pscustomobject]@{ Name=$name; Sign=[string](Get-ZeevField $team 'sign' ''); Code=[string](Get-ZeevField $team 'code' '') })
    }
    return [pscustomobject]@{ State='Success'; Teams=@($teams.ToArray()) }
}

function Resolve-CostCenterTeamCode($Team, $Configuration) {
    $candidates = @([string](Get-ZeevField $Team 'Name' ''), [string](Get-ZeevField $Team 'Sign' ''))
    foreach ($candidate in $candidates) {
        if (-not $candidate) { continue }
        $variants = @($candidate)
        $stripped = $candidate
        foreach ($suffix in $Configuration.IgnoredSuffixes) { $stripped = $stripped -replace ('\s*\(\s*' + [regex]::Escape($suffix) + '\s*\)\s*$'), '' }
        if ($stripped -cne $candidate) { $variants = @($stripped, $candidate) }
        foreach ($variant in $variants) {
            $key = ConvertTo-CostCenterKey $variant
            if ($key -and $Configuration.Lookup.ContainsKey($key) -and $Configuration.Lookup[$key]) { return [string]$Configuration.Lookup[$key] }
        }
    }
    return ''
}

function Find-NotionCostCenterOption([string]$Code, [string]$Name, [AllowEmptyCollection()][array]$Options) {
    $matches = @($Options | Where-Object {
        $optionName = ([string](Get-ZeevField $_ 'name' '')).Trim()
        $optionName -ceq $Code -or $optionName -match ('^0*' + [regex]::Escape($Code) + '\s*[-\u2013\u2014:|]') -or ($Name -and (ConvertTo-CostCenterKey $optionName) -ceq (ConvertTo-CostCenterKey $Name))
    })
    $ids = @($matches | ForEach-Object { [string](Get-ZeevField $_ 'id' '') } | Select-Object -Unique)
    if ($matches.Count -ge 1 -and $ids.Count -eq 1) { return [string]$matches[0].name }
    return ''
}

function Format-CostCenterLabel([string]$Code, $Configuration) {
    if ($Configuration.ByCode.Contains($Code)) { return $Code + ' (' + $Configuration.ByCode[$Code] + ')' }
    return $Code
}

function Resolve-CostCenterFromTeams {
    [CmdletBinding()]
    param([AllowNull()][string]$Username, [AllowEmptyCollection()][array]$Teams, [Parameter(Mandatory)]$CostCenters, [AllowEmptyCollection()][array]$NotionOptions = @())
    $result = [pscustomobject][ordered]@{ State='NoTeam'; Code=''; Name=''; OptionName=''; Observation=''; Origin=''; Username=$Username; Teams=@(); Codes=@(); UnmappedTeams=@() }
    $account = ConvertTo-ZeevAccountName $Username
    if ($account -and $CostCenters.Overrides.ContainsKey($account)) {
        $code = [string]$CostCenters.Overrides[$account]
        $result.Origin = 'UserOverride'; $result.Code = $code; $result.Name = [string]$CostCenters.ByCode[$code]
    } else {
        $codes = New-Object Collections.ArrayList; $unmapped = New-Object Collections.ArrayList
        foreach ($team in @($Teams)) {
            if ($null -eq $team) { continue }
            $code = Resolve-CostCenterTeamCode $team $CostCenters
            if ($code) { if (-not $codes.Contains($code)) { [void]$codes.Add($code) } }
            else { $label = [string](Get-ZeevField $team 'Name' ''); if ($label -and -not $unmapped.Contains($label)) { [void]$unmapped.Add($label) } }
        }
        $sorted = @($codes.ToArray() | Sort-Object { [int]$_ })
        $result.Codes = $sorted; $result.UnmappedTeams = @($unmapped.ToArray())
        $result.Teams = @(foreach ($team in @($Teams)) { if ($team) { [string](Get-ZeevField $team 'Name' '') } })
        if ($sorted.Count -eq 0) { $result.State = $(if ($unmapped.Count) {'UnmappedTeam'} else {'NoTeam'}); return $result }
        if ($sorted.Count -eq 1) {
            $result.Origin = 'ZeevTeam'; $result.Code = $sorted[0]; $result.Name = [string]$CostCenters.ByCode[$sorted[0]]
        } else {
            $result.State = 'Review'
            $labels = @(foreach ($code in $sorted) { Format-CostCenterLabel $code $CostCenters })
            if ($unmapped.Count) { $labels += @(foreach ($team in $unmapped) { 'time sem CC: ' + $team }) }
            $result.Observation = 'Revisar CC (Zeev): ' + ($labels -join ', ')
            return $result
        }
    }
    $option = Find-NotionCostCenterOption $result.Code $result.Name @($NotionOptions)
    if (-not $option) {
        $result.State = 'OptionMissing'
        $result.Observation = 'Revisar CC (Zeev): ' + (Format-CostCenterLabel $result.Code $CostCenters) + ' sem opção correspondente no Notion'
        return $result
    }
    $result.State = 'Resolved'; $result.OptionName = $option
    return $result
}

function Resolve-ZeevCostCenter {
    [CmdletBinding()]
    param([AllowNull()][string]$Account, [AllowNull()][string]$DisplayName = '', [AllowEmptyCollection()][array]$NotionOptions = @(),
        [string]$CostCentersPath = '', [string]$ZeevConfigurationPath = '', [string]$BaseUrl = '', [string]$Token = '')
    $result = [pscustomobject][ordered]@{ State='Unavailable'; Code=''; Name=''; OptionName=''; Observation=''; Origin=''; Username=(ConvertTo-ZeevAccountName $Account); ZeevUserId=''; ZeevName=''; Match=''; Teams=@(); Codes=@(); UnmappedTeams=@(); Message='' }
    $configuration = $null
    try {
        if ($env:INVENTARIOTI_ZEEV_DISABLED -eq '1') { $result.State='Disabled'; $result.Message='Consulta ao Zeev desativada.'; return $result }
        $centers = Get-CostCenterConfiguration -Path $CostCentersPath
        if ($centers.State -ne 'Ready') { $result.State='InvalidConfiguration'; $result.Message=$centers.Message; return $result }
        if (-not $result.Username) { $result.State='UnknownUser'; $result.Message='Usuário do Windows não identificado.'; return $result }
        if ($centers.Overrides.ContainsKey($result.Username)) {
            $resolved = Resolve-CostCenterFromTeams -Username $result.Username -Teams @() -CostCenters $centers -NotionOptions $NotionOptions
            foreach ($name in @('State','Code','Name','OptionName','Observation','Origin')) { $result.$name = $resolved.$name }
            $result.Message = 'CC definido pela exceção configurada para o usuário.'
            return $result
        }
        $configuration = Get-ZeevConfiguration -Path $ZeevConfigurationPath -BaseUrl $BaseUrl -Token $Token
        if ($configuration.State -ne 'Configured') { $result.State=$configuration.State; $result.Message=$configuration.Message; return $result }
        $users = Get-ZeevUsers $configuration
        if ($users.State -ne 'Success') { $result.State=$users.State; $result.Message='Não foi possível consultar os usuários do Zeev.'; return $result }
        $found = Find-ZeevUser -Users $users.Users -Account $Account -DisplayName $DisplayName
        $result.Match = $found.Match
        if ($found.State -ne 'Matched') { $result.State=$found.State; $result.Message='Usuário não localizado de forma única no Zeev.'; return $result }
        $result.ZeevUserId = [string](Get-ZeevField $found.User 'id' ''); $result.ZeevName = [string](Get-ZeevField $found.User 'name' '')
        $teams = Get-ZeevUserTeams $configuration $result.ZeevUserId
        if ($teams.State -ne 'Success') { $result.State=$teams.State; $result.Message='Não foi possível consultar os times do usuário no Zeev.'; return $result }
        $resolved = Resolve-CostCenterFromTeams -Username $result.Username -Teams $teams.Teams -CostCenters $centers -NotionOptions $NotionOptions
        foreach ($name in @('State','Code','Name','OptionName','Observation','Origin','Teams','Codes','UnmappedTeams')) { $result.$name = $resolved.$name }
        $result.Message = switch ($result.State) { 'Resolved' {'CC identificado pelo Zeev.'} 'Review' {'Mais de um CC no Zeev; revisão manual necessária.'} default {'CC não determinado pelo Zeev.'} }
        return $result
    } catch {
        $result.State='Unavailable'; $result.Observation=''; $result.Message='Falha inesperada ao consultar o Zeev; inventário preservado.'
        return $result
    } finally {
        if ($configuration) { $configuration.Token = $null }
    }
}
# ---- fim Zeev.psm1 ----

# ---- início Sincronizacao.psm1 ----
function ConvertTo-SyncCanonical($Value) {
    if ($null -eq $Value) { return $null }
    if ($Value -is [Collections.IDictionary]) {
        $map=[ordered]@{}
        foreach ($key in @($Value.Keys | Sort-Object -CaseSensitive)) { $map[[string]$key]=ConvertTo-SyncCanonical $Value[$key] }
        return $map
    }
    if ($Value -is [pscustomobject]) {
        $map=[ordered]@{}
        foreach ($name in @($Value.PSObject.Properties | ForEach-Object {$_.Name} | Sort-Object -CaseSensitive)) { $map[$name]=ConvertTo-SyncCanonical $Value.$name }
        return $map
    }
    if ($Value -is [array]) { return ,@($Value | ForEach-Object { ConvertTo-SyncCanonical $_ }) }
    return $Value
}

function Get-SyncHash($Value) {
    $json=if($null -eq $Value){'null'}else{ConvertTo-Json -InputObject (ConvertTo-SyncCanonical $Value) -Depth 70 -Compress}
    $sha=[Security.Cryptography.SHA256]::Create()
    try { ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($json)))).Replace('-','').ToLowerInvariant() }
    finally { $sha.Dispose() }
}

function Get-SyncPlanHash($Plan) {
    $fields=[ordered]@{}
    foreach ($property in $Plan.PSObject.Properties) { if ($property.Name -ne 'ConfirmationCode') { $fields[$property.Name]=$property.Value } }
    Get-SyncHash $fields
}

function New-SyncState([string]$State,[string]$Message) { [pscustomobject]@{State=$State;Message=$Message} }

function ConvertTo-NotionRichText([string]$Text) {
    $items=@()
    for ($index=0; $index -lt $Text.Length;) {
        $length=[math]::Min(2000,$Text.Length-$index)
        if ($index+$length -lt $Text.Length -and [char]::IsHighSurrogate($Text[$index+$length-1])) { $length-- }
        $items+=@{type='text';text=@{content=$Text.Substring($index,$length)}}
        $index+=$length
    }
    return ,$items
}

function Get-PageSignature($Page) {
    $values=[ordered]@{}
    foreach($definition in (Get-NotionDefinitions)){$values[$definition.Id]=Get-PropertySignature $Page $definition}
    Get-SyncHash @{Id=$Page.id;LastEdited=$Page.last_edited_time;Properties=$values;Archived=(Get-NotionField $Page 'archived' $false);InTrash=(Get-NotionField $Page 'in_trash' $false)}
}

function Get-PropertySignature($Page,$Definition) {
    $property=Get-NotionField $Page.properties $Definition.Name
    $value=Get-NotionField $property $Definition.Type
    switch($Definition.Type){
        {$_ -in @('select','status')} {return Get-SyncHash @{Type=$Definition.Type;Id=(Get-NotionField $value 'id')}}
        'files' {
            $files=@(foreach($file in $value){
                $type=Get-NotionField $file 'type';$url=Get-NotionField (Get-NotionField $file $type) 'url' ''
                if($type -eq 'file'){
                    $uri=$null
                    if([uri]::TryCreate($url,[UriKind]::Absolute,[ref]$uri)){$url=$uri.GetLeftPart([UriPartial]::Path)}
                }
                @{Name=(Get-NotionField $file 'name');Type=$type;Url=$url;Id=(Get-NotionField $file 'id')}
            })
            return Get-SyncHash $files
        }
        {$_ -in @('title','rich_text')} {
            $items=@(foreach($item in $value){
                if((Get-NotionField $item 'type') -eq 'text'){
                    @{Type='text';Content=(Get-NotionField (Get-NotionField $item 'text') 'content');Link=(Get-NotionField (Get-NotionField $item 'text') 'link');Annotations=(Get-ComparableAnnotations $item)}
                }else{$item}
            })
            return Get-SyncHash $items
        }
        default {return Get-SyncHash $value}
    }
}

function Add-SyncObservationNote {
    # Acrescenta uma nota em Observações preservando o conteúdo e a formatação existentes.
    param($Context,$Page,[string]$Note,$Properties,$Changes,[string]$Origin='Zeev')
    if ([string]::IsNullOrWhiteSpace($Note)) { return $false }
    $notesId=$Context.PropertyIds['Observações']
    if ($Properties.Contains($notesId)) { return $false }
    $before=if($Page){Get-NotionPropertyText $Page 'Observações'}else{''}
    if ($before -and $before.IndexOf($Note,[StringComparison]::Ordinal) -ge 0) { return $false }
    $safe=@()
    if ($Page) {
        $rich=@(Get-NotionField (Get-NotionField $Page.properties 'Observações') 'rich_text' @())
        if ($rich.Count -ge 99) { return $false }
        foreach ($item in $rich) {
            if ($null -eq $item) { continue }
            $link=Get-NotionField (Get-NotionField $item 'text') 'link'
            $href=Get-NotionField $item 'href' ''
            if ($item.type -ne 'text' -or ($href -and $href -cne (Get-NotionField $link 'url' '')) -or (Get-NotionField $item 'text').content.Length -gt 2000 -or @($item.PSObject.Properties.Name | Where-Object {$_ -notin @('type','text','annotations','plain_text','href')}).Count -gt 0) { return $false }
            $copy=@{type='text';text=@{content=$item.text.content}}
            if($link){$copy.text.link=$link}
            $annotations=Get-NotionField $item 'annotations';if($annotations){$copy.annotations=$annotations}
            $safe+=$copy
        }
    }
    $addition=$(if($before){' | '}else{''}) + $Note
    foreach($part in (ConvertTo-NotionRichText $addition)){$safe+=$part}
    if ($safe.Count -gt 100) { return $false }
    $Properties[$notesId]=@{rich_text=@($safe)}
    [void]$Changes.Add([pscustomobject][ordered]@{Property='Observações';PropertyId=$notesId;Before=$before;After=($before+$addition);Origin=$Origin;ChangeType='Append';RequiresConfirmation=$true;Conflicts=@()})
    return $true
}

function New-NotionSyncPlan {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Inventory,
        [Collections.IDictionary]$Overrides=@{},[string]$ManualPageId='',
        [switch]$ConfirmAssociation,[switch]$ConfirmNew,[switch]$ConfirmReview,[switch]$ReplaceIncompleteConfiguration,$ReregistrationAuthorization=$null)
    $review=Get-ReviewedInventory $Inventory $Overrides $ConfirmReview.IsPresent
    if ($review.State -ne 'Ready') { return $review }
    $effective=$review.Inventory
    $originalManufacturer=$effective.Hardware.Manufacturer
    $effective.Hardware.Manufacturer=ConvertTo-NotionManufacturer $originalManufacturer
    $schema=Get-NotionSchema $Context
    if ($schema.State -ne 'Ready') { return $schema }
    # Um inventário novo consulta a base; o diário concluído não é um bloqueio por equipamento.
    $journalState=Get-PreviewJournalState $Context $effective.Identity.AssetId
    if($journalState.State -ne 'Ready'){return $journalState}
    try{$retired=Get-RetiredRegistrationIds $journalState.Previous}catch{return New-SyncState 'Uncertain' 'Histórico de recadastros inválido.'}
    if($journalState.Previous -and (Get-ProcessedPlanHashes $journalState.Previous).Count -gt 0){$retired+=@([string](Get-NotionField $journalState.Previous 'PageId' ''))}
    if($ReregistrationAuthorization){
        $authorizationCheck=Test-RegistrationAuthorization $Context $Inventory $ReregistrationAuthorization -Overrides $Overrides -ConfirmReview:$ConfirmReview
        if($authorizationCheck.State -ne 'Ready'){return $authorizationCheck}
        $retired=$authorizationCheck.RetiredPageIds
    }
    $found=Find-NotionEquipment $Context $effective -RetiredPageIds $retired
    if ($found.State -in @('ConnectionError','Conflict','Duplicate','InvalidIdentifier')) { return $found }
    $knownHistory=@()
    if($journalState.Previous){$knownHistory=Get-ProcessedPlanHashes $journalState.Previous}
    if($journalState.Previous -and $knownHistory.Count -gt 0 -and $found.Matches.Count -eq 0 -and -not $ReregistrationAuthorization){
        $priorPage=[string](Get-NotionField $journalState.Previous 'PageId' '')
        if(-not $ManualPageId -or -not $ConfirmAssociation -or $ManualPageId -ne $priorPage){
            return [pscustomobject]@{State='PriorRegistration';Message='Há um cadastro anterior verificado, mas a pesquisa atual não confirmou sua identidade. Confira o registro anterior antes de associar ou cadastrar; nenhuma nova criação foi autorizada.';PageId=$priorPage;AnalyzedRecords=$found.AnalyzedRecords;MatchCount=$found.MatchCount;StatusCode=$found.StatusCode;SearchedIdentifier=$effective.Identity.AssetId}
        }
    }
    $page=$null; $manualAssociation=$false
    if ($ManualPageId) {
        if (-not $ConfirmAssociation) { return New-SyncState 'ManualReview' 'Associação manual exige confirmação explícita de identidade física.' }
        $pageGuid=[guid]::Empty
        if (-not [guid]::TryParse($ManualPageId,[ref]$pageGuid)) { return New-SyncState 'ValidationError' 'PageID inválido.' }
        if (@($found.Matches | Where-Object {$_.id -ne $pageGuid.ToString()}).Count -gt 0) { return New-SyncState 'Conflict' 'Outro registro já corresponde à identidade.' }
        $selected=Get-NotionPage $Context $pageGuid
        if ($selected.State -ne 'Ready') { return $selected }
        $page=$selected.Page
        if (@($found.Pages | Where-Object {$_.id -eq $page.id}).Count -eq 0) { return New-SyncState 'Conflict' 'Página não pertence ao conjunto pesquisado.' }
        foreach ($name in @('S/N (Serial Number)','Service Tag')) {
            $old=Get-NotionPropertyText $page $name
            if ((Test-AssetIdentifier $old) -and (ConvertTo-NormalizedIdentifier $old) -ne $effective.Identity.SerialNumber) { return New-SyncState 'Conflict' 'Serial existente diverge da identidade confirmada.' }
        }
        if ((Get-NotionPropertyText $page 'Tipo') -and (Get-NotionPropertyText $page 'Tipo') -ne $effective.Hardware.ComputerType) { return New-SyncState 'Conflict' 'Tipo existente incompatível.' }
        if ((ConvertTo-NotionManufacturer (Get-NotionPropertyText $page 'Marca')) -ne $effective.Hardware.Manufacturer.Trim() -or (Get-NotionPropertyText $page 'Modelo e Especificações').Trim() -ne $effective.Hardware.Model.Trim()) { return New-SyncState 'ManualReview' 'Marca/modelo da associação manual precisam corresponder aos dados físicos revisados.' }
        $manualAssociation=$true
    } elseif ($found.State -eq 'Existing') {
        $selected=Get-NotionPage $Context ([guid]$found.Matches[0].id)
        if ($selected.State -ne 'Ready') { return $selected }; $page=$selected.Page
        if ((Get-PageSignature $page) -ne (Get-PageSignature $found.Matches[0])) { return New-SyncState 'ConcurrentChange' 'Registro mudou durante a pesquisa.' }
    } elseif ($found.State -eq 'ManualReview' -and ($found.Matches.Count -gt 0 -or -not $ConfirmNew)) {
        return [pscustomobject]@{State='ManualReview';Message='Revise os registros encontrados. Para cadastrar outro equipamento, confirme que nenhum deles corresponde ao equipamento que deseja cadastrar. Nenhum candidato será excluído ou alterado.';CandidateReviewStatement='Nenhum dos registros encontrados corresponde ao equipamento que desejo cadastrar';Candidates=$found.Candidates;AnalyzedRecords=$found.AnalyzedRecords;MatchCount=$found.MatchCount;StatusCode=$found.StatusCode;SearchedIdentifier=$effective.Identity.AssetId}
    }
    $operation=if($page){'Update'}else{'Create'}
    if($page){
        foreach($pair in @(@('Status','Status'),@('Localização','Location'),@('CC','CostCenter'),@('Responsável','Responsible'))){
            if(-not $Overrides.Contains($pair[1])){$effective.Manual.($pair[1])=Get-NotionPropertyText $page $pair[0]}
        }
    }
    $responsible=Get-ResponsibleIdentification -Inventory $effective -Options @($schema.Options['Responsável'])
    $responsible.CurrentName=if($page){Get-NotionPropertyText $page 'Responsável'}else{''}
    $responsible.SelectedName=$effective.Manual.Responsible
    $responsibleAuto=$false
    $costCenter=[pscustomobject][ordered]@{State='Skipped';Code='';Name='';OptionName='';Observation='';Origin='';Username='';Teams=@();Codes=@();Message='CC informado pelo operador; Zeev não consultado.'}
    $costCenterAuto=$false
    if(-not $Overrides.Contains('CostCenter')){
        try{
            $account=Get-NotionField $effective 'LoggedOnUser' ''
            $display=''
            $sessionInfo=Get-NotionField $effective 'InteractiveUser'
            if($sessionInfo){$display=[string](Get-NotionField $sessionInfo 'DisplayName' '')}
            $optionsCC=@(if($schema.Options.ContainsKey('CC')){$schema.Options['CC']})
            $costCenter=Resolve-ZeevCostCenter -Account $account -DisplayName $display -NotionOptions $optionsCC
        }catch{$costCenter.State='Unavailable';$costCenter.Message='Falha ao consultar o Zeev; inventário preservado.'}
        if($costCenter.State -eq 'Resolved'){
            $currentCC=if($page){Get-NotionPropertyText $page 'CC'}else{''}
            if(-not $page -and -not $effective.Manual.CostCenter){$effective.Manual.CostCenter=$costCenter.OptionName;$costCenterAuto=$true}
            elseif($page -and -not $currentCC){$effective.Manual.CostCenter=$costCenter.OptionName;$costCenterAuto=$true}
        }
    }
    if($Overrides.Contains('Responsible')){$responsible.Action='Manual';$responsible.Origin='Operator'}
    elseif($page -and $responsible.CurrentName){
        $responsible.Origin='Notion';$responsible.Action='Preserved'
        if($responsible.State -eq 'Matched' -and (ConvertTo-ResponsibleComparisonName $responsible.CurrentName) -cne (ConvertTo-ResponsibleComparisonName $responsible.IdentifiedName)){$responsible.Action='Conflict'}
    }
    elseif(-not $page -and $effective.Manual.Responsible){$responsible.Action='Manual';$responsible.Origin='InventoryManual'}
    elseif($responsible.State -eq 'Matched'){
        $effective.Manual.Responsible=$responsible.IdentifiedName;$responsible.SelectedName=$responsible.IdentifiedName
        $responsible.Action='AutoFill';$responsible.Origin='WindowsUser';$responsibleAuto=$true
    }
    if (-not $page -and ($effective.ReviewRequired -or -not $effective.Hardware.ConfigurationComplete) -and -not ($ConfirmReview -and $Overrides.Contains('Configuration'))) { return [pscustomobject]@{State='ManualReview';Message='Coleta nova incompleta ou com pendências exige revisão e configuração explicitamente conferida.';Operation='Create';EffectiveInventory=$effective;ResponsibleIdentification=$responsible} }
    $properties=[ordered]@{}; $changes=New-Object Collections.ArrayList; $pending=New-Object Collections.ArrayList
    function Add-ProposedProperty([string]$Name,[string]$Value,[string]$Origin,[bool]$Required=$false) {
        if ([string]::IsNullOrWhiteSpace($Value)) { if($Required){[void]$pending.Add([pscustomobject]@{Property=$Name;Value='';Reason='Required'})}; return }
        $definition=$schema.Definitions | Where-Object {$_.Name -eq $Name} | Select-Object -First 1
        $before=if($page){Get-NotionPropertyText $page $Name}else{''}
        $same=$before -ceq $Value
        if ($Name -in @('ID Patrimonial','S/N (Serial Number)','Service Tag')) { $same=(ConvertTo-NormalizedIdentifier $before) -ceq (ConvertTo-NormalizedIdentifier $Value) }
        if ($same -and $definition.Type -notin @('select','status')) { return }
        $body=@{}
        if ($definition.Type -in @('select','status')) {
            $matches=@($schema.Options[$Name] | Where-Object {$_.name.Trim() -eq $Value.Trim()})
            if ($matches.Count -ne 1) { [void]$pending.Add([pscustomobject]@{Property=$Name;Value=$Value;Reason=$(if($matches.Count){'OptionAmbiguous'}else{'OptionMissing'})}); return }
            if($page -and (Get-NotionField (Get-NotionField (Get-NotionField $page.properties $Name) $definition.Type) 'id') -eq $matches[0].id){return}
            $body[$definition.Type]=@{id=$matches[0].id}
        } else { $body[$definition.Type]=ConvertTo-NotionRichText $Value }
        $properties[$definition.Id]=$body
        [void]$changes.Add([pscustomobject][ordered]@{Property=$Name;PropertyId=$definition.Id;Before=$before;After=$Value;Origin=$Origin;ChangeType=$(if($before){'Update'}else{'Set'});RequiresConfirmation=$true;Conflicts=@()})
    }
    foreach ($pair in @(@('ID Patrimonial',$effective.Identity.AssetId,'SerialNumber'),@('S/N (Serial Number)',$effective.Identity.SerialNumber,'SerialNumber'),@('Service Tag',$effective.Identity.ServiceTag,'SerialNumber'),@('Marca',$effective.Hardware.Manufacturer,'Manufacturer'),@('Modelo e Especificações',$effective.Hardware.Model,'Model'),@('Tipo',$effective.Hardware.ComputerType,'ComputerType'))) {
        Add-ProposedProperty $pair[0] $pair[1] $(if($Overrides.Contains($pair[2])){'Operator'}elseif($pair[0] -eq 'Marca' -and $originalManufacturer -cne $effective.Hardware.Manufacturer){'Normalized'}else{'Collected'}) ($pair[0] -ne 'Service Tag')
    }
    $preserved=@()
    if ($effective.Hardware.ConfigurationComplete -or ($ReplaceIncompleteConfiguration -and $ConfirmReview) -or (-not $page -and $Overrides.Contains('Configuration') -and $ConfirmReview)) {
        Add-ProposedProperty 'Configuração' $effective.Hardware.Configuration $(if($Overrides.Contains('Configuration') -or $ReplaceIncompleteConfiguration){'Operator'}else{'Collected'}) $true
    } else { $preserved+='Configuração'; if(-not $page){ return New-SyncState 'ManualReview' 'Configuração incompleta impede cadastro.' } }
    foreach ($pair in @(@('Status','Status'),@('Localização','Location'),@('CC','CostCenter'),@('Responsável','Responsible'))) {
        if (-not $page -or $Overrides.Contains($pair[1]) -or ($pair[1] -eq 'Responsible' -and $responsibleAuto) -or ($pair[1] -eq 'CostCenter' -and $costCenterAuto)) { Add-ProposedProperty $pair[0] $effective.Manual.($pair[1]) $(if($Overrides.Contains($pair[1])){'Operator'}elseif($pair[1] -eq 'Responsible' -and $responsibleAuto){'WindowsUser'}elseif($pair[1] -eq 'CostCenter' -and $costCenterAuto){'Zeev'}else{'InventoryManual'}) (-not $page) }
    }
    if ($pending.Count -gt 0) {
        $state=if(@($pending | Where-Object {$_.Reason -eq 'Required'}).Count){'ValidationError'}else{'PendingOption'}
        return [pscustomobject]@{State=$state;Message='Há campos obrigatórios ou opções que exigem intervenção do operador.';PendingOptions=@($pending.ToArray());SuggestedStatus='Em uso';AnalyzedRecords=$found.AnalyzedRecords;MatchCount=$found.MatchCount;StatusCode=$found.StatusCode;SearchedIdentifier=$effective.Identity.AssetId;PageId=$(if($page){$page.id}else{''});BasePage=$page;EffectiveInventory=$effective;Operation=$operation;ResponsibleIdentification=$responsible}
    }
    if ($page -and $properties.Contains('title')) {
        $old=Get-NotionPropertyText $page 'ID Patrimonial'
        if (-not [string]::IsNullOrWhiteSpace($old)) {
            $marker='ID patrimonial anterior: ' + $old
            $notes=Get-NotionPropertyText $page 'Observações'
            $markerPattern='(?i)(^|\s*\|\s*)'+[regex]::Escape($marker)+'(?=\s*(\||$))'
            if ($notes -notmatch $markerPattern) {
                $rich=@($page.properties.'Observações'.rich_text); $safe=@()
                if ($rich.Count -ge 99) { return New-SyncState 'ManualReview' 'Observações extensas exigem migração manual.' }
                foreach ($item in $rich) {
                    $link=Get-NotionField (Get-NotionField $item 'text') 'link'
                    $href=Get-NotionField $item 'href' ''
                    if ($item.type -ne 'text' -or ($href -and $href -cne (Get-NotionField $link 'url' '')) -or (Get-NotionField $item 'text').content.Length -gt 2000 -or @($item.PSObject.Properties.Name | Where-Object {$_ -notin @('type','text','annotations','plain_text','href')}).Count -gt 0) { return New-SyncState 'ManualReview' 'Observações complexas não podem ser preservadas automaticamente.' }
                    $copy=@{type='text';text=@{content=$item.text.content}}
                    if($link){$copy.text.link=$link}
                    $annotations=Get-NotionField $item 'annotations';if($annotations){$copy.annotations=$annotations}
                    $safe+=$copy
                }
                $addition=$(if($notes){' | '}else{''}) + $marker
                foreach($part in (ConvertTo-NotionRichText $addition)){$safe+=$part}
                if ($safe.Count -gt 100) { return New-SyncState 'ManualReview' 'Observações excedem o limite; migração manual necessária.' }
                $notesId=$Context.PropertyIds['Observações']
                $properties[$notesId]=@{rich_text=@($safe)}
                [void]$changes.Add([pscustomobject][ordered]@{Property='Observações';PropertyId=$notesId;Before=$notes;After=($notes+$addition);Origin='Migration';ChangeType='Append';RequiresConfirmation=$true;Conflicts=@()})
            }
        }
    }
    if ($costCenter.Observation) { [void](Add-SyncObservationNote $Context $page $costCenter.Observation $properties $changes) }
    $payload=@{properties=$properties}
    if (-not $page) { $payload.parent=@{type='data_source_id';data_source_id=$Context.DataSourceId} }
    $plan=[pscustomobject][ordered]@{
        State=$(if($properties.Count){'Ready'}else{'NoChanges'});Message=$(if($properties.Count){'Revisar cada propriedade antes de confirmar.'}else{'Nenhuma propriedade precisa de alteração.'})
        PlanId=[guid]::NewGuid().ToString();CreatedAt=[DateTimeOffset]::UtcNow.ToString('o');Environment=$Context.Environment;DatabaseId=$Context.DatabaseId;DataSourceId=$Context.DataSourceId
        Operation=$operation;PageId=$(if($page){$page.id}else{''});AssetId=$effective.Identity.AssetId
        SourceInventory=($Inventory | ConvertTo-Json -Depth 30 | ConvertFrom-Json);Overrides=$Overrides;EffectiveInventory=$effective
        ManualAssociation=$manualAssociation;ConfirmReview=$ConfirmReview.IsPresent;ReplaceIncompleteConfiguration=$ReplaceIncompleteConfiguration.IsPresent
        BasePage=$(if($page){$page | ConvertTo-Json -Depth 40 | ConvertFrom-Json}else{$null});BaseSignature=$(if($page){Get-PageSignature $page}else{''});SchemaHash=(Get-SyncHash $schema.Data.properties)
        Payload=$payload;Changes=@($changes.ToArray());PreservedProperties=@($preserved);CandidatesReviewed=$ConfirmNew.IsPresent
        ResponsibleIdentification=$responsible
        CostCenterResolution=$costCenter
        ReregistrationAuthorization=$ReregistrationAuthorization
        ConfirmationCode=''
        AnalyzedRecords=$found.AnalyzedRecords;MatchCount=$found.MatchCount;StatusCode=$found.StatusCode
    }
    $plan.ConfirmationCode=Get-SyncPlanHash $plan
    return $plan
}

function Write-SyncJson([string]$Path,$Value,[switch]$NewOnly) {
    $json=$Value | ConvertTo-Json -Depth 70
    if ($json -match '(?i)(ntn_|secret_)[a-z0-9]{12,}|Bearer\s+\S+') { throw 'Arquivo bloqueado: conteúdo semelhante a credencial.' }
    $directory=[IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Path)); [void][IO.Directory]::CreateDirectory($directory)
    if ($NewOnly) {
        $stream=New-Object IO.FileStream($Path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        try { $bytes=[Text.Encoding]::UTF8.GetBytes($json); $stream.Write($bytes,0,$bytes.Length);$stream.Flush() } finally {$stream.Dispose()}
    } else {
        $temporary=Join-Path $directory ([guid]::NewGuid().ToString('N')+'.tmp')
        try {
            [IO.File]::WriteAllText($temporary,$json,(New-Object Text.UTF8Encoding($false)))
            [IO.File]::Replace($temporary,$Path,[NullString]::Value)
        } finally { if([IO.File]::Exists($temporary)){[IO.File]::Delete($temporary)} }
    }
}

function Get-SyncJournalPath($Context,[string]$AssetId) { Join-Path $Context.DataDirectory ('operacoes\' + (Get-SyncHash (ConvertTo-NormalizedIdentifier $AssetId)) + '.operation.json') }

function Get-ProcessedPlanHashes($Journal) {
    $hashes=Get-NotionField $Journal 'ProcessedPlanHashes' @()
    if($hashes -isnot [array]){throw 'Histórico do diário inválido.'}
    if($hashes.Count -gt 10000){throw 'Histórico do diário excede o limite.'}
    foreach($hash in $hashes){if($hash -isnot [string] -or $hash -notmatch '^[a-fA-F0-9]{64}$'){throw 'Histórico do diário inválido.'}}
    if((Get-NotionField $Journal 'Status') -eq 'Completed'){
        $hash=Get-NotionField $Journal 'PlanHash' ''
        if($hash -isnot [string] -or $hash -notmatch '^[a-fA-F0-9]{64}$'){throw 'Plano concluído inválido.'}
        $hashes+=$hash
    }
    return ,@($hashes | Select-Object -Unique)
}

function Get-PreviewJournalState($Context,[string]$AssetId) {
    $path=Get-SyncJournalPath $Context $AssetId
    if(-not [IO.File]::Exists($path)){return [pscustomobject]@{State='Ready';Previous=$null}}
    try{
        $previous=[IO.File]::ReadAllText($path) | ConvertFrom-Json -ErrorAction Stop
        if((Get-NotionField $previous 'Environment' 'Producao') -cne $Context.Environment -or (Get-NotionField $previous 'DataSourceId' '30426f20-6924-80e6-aa7a-000b5a14ac44') -ne $Context.DataSourceId -or (Get-NotionField $previous 'DatabaseId' '30426f20-6924-8052-b198-d9be73be8655') -ne $Context.DatabaseId){return New-SyncState 'EnvironmentMismatch' 'Diário de outro destino exige revisão; nenhum plano foi liberado.'}
        $null=Get-ProcessedPlanHashes $previous
        if((Get-NotionField $previous 'Status') -notin @('Completed','Rejected')){return New-SyncState 'Uncertain' 'Existe uma tentativa pendente ou incerta. Reconcilie por leitura antes de preparar outra gravação.'}
        return [pscustomobject]@{State='Ready';Previous=$previous}
    }catch{return New-SyncState 'Uncertain' 'Diário local inválido ou indisponível. Preserve o arquivo e reconcilie antes de continuar.'}
}

function Get-AttemptGate($Previous,$Plan,[bool]$AllowReregistration=$false) {
    if((Get-NotionField $Previous 'Environment' 'Producao') -cne $Plan.Environment -or (Get-NotionField $Previous 'DataSourceId' '30426f20-6924-80e6-aa7a-000b5a14ac44') -ne $Plan.DataSourceId -or (Get-NotionField $Previous 'DatabaseId' '30426f20-6924-8052-b198-d9be73be8655') -ne $Plan.DatabaseId){return 'EnvironmentMismatch'}
    $status=Get-NotionField $Previous 'Status' ''
    if($status -notin @('Completed','Rejected')){return 'Uncertain'}
    try{$processed=Get-ProcessedPlanHashes $Previous}catch{return 'Uncertain'}
    if($processed -contains $Plan.ConfirmationCode){return 'AlreadyProcessed'}
    if($processed.Count -ge 10000){return 'Uncertain'}
    if($Plan.Operation -eq 'Create' -and $processed.Count -gt 0 -and -not $AllowReregistration){return 'PriorRegistration'}
    if($status -eq 'Rejected'){
        $retryDate=[DateTimeOffset]::MinValue
        if([DateTimeOffset]::TryParse([string](Get-NotionField $Previous 'RetryNotBefore' ''),[ref]$retryDate) -and $retryDate -gt [DateTimeOffset]::UtcNow){return 'RateLimited'}
        if($Previous.PlanHash -eq $Plan.ConfirmationCode){return 'AttemptRejected'}
        return ''
    }
    if($Plan.Operation -eq 'Create' -and -not $AllowReregistration){return 'PriorRegistration'}
    return ''
}

function Write-SyncEvent($Context,[string]$Event,[string]$Status) {
    # Falha do diário bloqueia escrita; falha de log diagnóstico nunca deve disparar reenvio.
    try { $null=Write-InventoryLog -Directory (Join-Path $Context.DataDirectory 'logs') -Event $Event -Status $Status -Environment $Context.Environment -DataSourceId $Context.DataSourceId } catch { }
}

function Test-PageMatchesPayload($Page,$Payload,$Context) {
    foreach ($entry in $Payload.properties.GetEnumerator()) {
        $definition=@(Get-NotionDefinitions $Context | Where-Object {$_.Id -eq $entry.Key})
        if ($definition.Count -ne 1) { return $false }
        $definition=$definition[0]; $actual=Get-NotionField $Page.properties $definition.Name
        if ($null -eq $actual) {return $false}
        $expected=$entry.Value[$definition.Type]
        if ($definition.Type -in @('select','status')) { if ((Get-NotionField (Get-NotionField $actual $definition.Type) 'id') -ne $expected.id) {return $false} }
        else {
            $expectedText=(@($expected | ForEach-Object { Get-NotionField (Get-NotionField $_ 'text') 'content' '' }) -join '')
            if ((Get-NotionPropertyText $Page $definition.Name) -cne $expectedText) {return $false}
            if ($definition.Name -eq 'Observações') {
                $actualItems=@($actual.rich_text)
                if ($actualItems.Count -ne @($expected).Count) {return $false}
                for($i=0;$i -lt $actualItems.Count;$i++) {
                    if ((Get-SyncHash (Get-ComparableAnnotations $actualItems[$i])) -ne (Get-SyncHash (Get-ComparableAnnotations $expected[$i]))) {return $false}
                    if ((Get-SyncHash (Get-NotionField (Get-NotionField $actualItems[$i] 'text') 'link')) -ne (Get-SyncHash (Get-NotionField (Get-NotionField $expected[$i] 'text') 'link'))) {return $false}
                }
            }
        }
    }
    return $true
}

function Get-ComparableAnnotations($Item) {
    $annotations=Get-NotionField $Item 'annotations'
    $result=[ordered]@{}
    foreach($name in @('bold','italic','strikethrough','underline','code')){$result[$name]=[bool](Get-NotionField $annotations $name $false)}
    $result.color=[string](Get-NotionField $annotations 'color' 'default')
    return $result
}

function Invoke-NotionSyncPlan {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Plan,[string]$ConfirmationCode='', [switch]$DryRun)
    if((Get-NotionField $Plan 'State') -in @('Ready','NoChanges')){
        if(-not (Test-NotionContextEnvironment $Context) -or (Get-NotionField $Plan 'Environment') -cne $Context.Environment -or (Get-NotionField $Plan 'DatabaseId') -ne $Context.DatabaseId -or (Get-NotionField $Plan 'DataSourceId') -ne $Context.DataSourceId){return New-SyncState 'EnvironmentMismatch' 'Plano e contexto pertencem a destinos diferentes; preparar nova prévia.'}
        if((Get-SyncPlanHash $Plan) -cne $Plan.ConfirmationCode){return New-SyncState 'PlanChanged' 'Plano alterado; preparar nova prévia e confirmar novamente.'}
    }
    if ((Get-NotionField $Plan 'State') -eq 'NoChanges') {
        $journalState=Get-PreviewJournalState $Context $Plan.AssetId
        if($journalState.State -ne 'Ready'){return $journalState}
        return New-SyncState 'NoChanges' 'Nenhuma propriedade precisa de alteração.'
    }
    if ((Get-NotionField $Plan 'State') -ne 'Ready') {return New-SyncState 'Blocked' 'Plano contém pendências; nenhuma escrita autorizada.'}
    if ((Get-SyncPlanHash $Plan) -cne $Plan.ConfirmationCode) {return New-SyncState 'PlanChanged' 'Plano alterado; preparar nova prévia e confirmar novamente.'}
    if ($DryRun) {return [pscustomobject]@{State='DryRun';Changes=$Plan.Changes;Message='Simulação: nenhuma escrita, backup ou diário gerado.'}}
    if (-not $ConfirmationCode -or $ConfirmationCode -cne $Plan.ConfirmationCode) {return New-SyncState 'Cancelled' 'Confirmação não fornecida ou divergente; nenhuma gravação.'}
    if(-not $Context.EnvironmentExplicit){return New-SyncState 'EnvironmentRequired' 'Selecione explicitamente Producao ou Homologacao para gravar.'}
    if ($Plan.DataSourceId -ne $Context.DataSourceId -or $Plan.Operation -notin @('Create','Update')) {return New-SyncState 'Blocked' 'Contexto de destino incompatível.'}
    $journalPath=Get-SyncJournalPath $Context $Plan.AssetId
    $reregistration=Get-NotionField $Plan 'ReregistrationAuthorization'
    $reregistrationAllowed=$false
    $retired=@()
    if($reregistration){
        if($Plan.Operation -ne 'Create'){return New-SyncState 'Blocked' 'Autorização de recadastro exige plano de criação.'}
        if([IO.File]::Exists($journalPath)){
            try{$prior=[IO.File]::ReadAllText($journalPath)|ConvertFrom-Json -ErrorAction Stop;$earlyGate=Get-AttemptGate $prior $Plan;if($earlyGate -in @('AlreadyProcessed','Uncertain','EnvironmentMismatch','RateLimited','AttemptRejected')){return New-SyncState $earlyGate 'O diário bloqueia o reenvio; consulte ou reconcilie a tentativa anterior.'}}catch{return New-SyncState 'Uncertain' 'Diário inválido; recadastro bloqueado.'}
        }
        $authorizationCheck=Test-RegistrationAuthorization $Context $Plan.SourceInventory $reregistration -Overrides $Plan.Overrides -ConfirmReview:$Plan.ConfirmReview
        if($authorizationCheck.State -ne 'Ready'){return $authorizationCheck}
        $reregistrationAllowed=$true;$retired=$authorizationCheck.RetiredPageIds
    }
    if ([IO.File]::Exists($journalPath)) {
        try { $previous=[IO.File]::ReadAllText($journalPath) | ConvertFrom-Json -ErrorAction Stop }
        catch {return New-SyncState 'Uncertain' 'Diário inválido; revisão manual obrigatória antes de qualquer nova tentativa.'}
        $gate=Get-AttemptGate $previous $Plan $reregistrationAllowed
        if($gate){return New-SyncState $gate 'Tentativa anterior bloqueia este plano. Resultado pendente/incerto exige reconciliação; rejeição conhecida exige aguardar o limite e preparar nova prévia.'}
        if(-not $reregistrationAllowed){try{$retired=Get-RetiredRegistrationIds $previous}catch{return New-SyncState 'Uncertain' 'Histórico inválido.'}}
    }
    $schema=Get-NotionSchema $Context
    if ($schema.State -ne 'Ready') {return $schema}
    if ((Get-SyncHash $schema.Data.properties) -ne $Plan.SchemaHash) {return New-SyncState 'SchemaChanged' 'Esquema/opções mudaram após a prévia; revisar novo plano.'}
    $found=Find-NotionEquipment $Context $Plan.EffectiveInventory -RetiredPageIds $retired
    if ($found.State -in @('ConnectionError','Duplicate','Conflict','InvalidIdentifier')) {return $found}
    if ($Plan.Operation -eq 'Create' -and ($found.State -ne 'New' -and -not ($found.State -eq 'ManualReview' -and $Plan.CandidatesReviewed -and $found.Matches.Count -eq 0))) {return New-SyncState 'Conflict' 'Cadastro bloqueado pela nova pesquisa; revisar registros encontrados.'}
    if ($Plan.Operation -eq 'Update' -and @($found.Matches | Where-Object {$_.id -ne $Plan.PageId}).Count -gt 0) {return New-SyncState 'Conflict' 'Outro registro passou a corresponder à identidade.'}
    $backupPath=''
    if ($Plan.Operation -eq 'Update') {
        $latest=Get-NotionPage $Context ([guid]$Plan.PageId)
        if ($latest.State -ne 'Ready') {return $latest}
        if ((Get-PageSignature $latest.Page) -ne $Plan.BaseSignature) {return New-SyncState 'ConcurrentChange' 'Registro foi alterado após a prévia.'}
        $backupPath=Join-Path $Context.DataDirectory ('backups\' + [guid]::NewGuid().ToString('N') + '.backup.json')
        try {
            Write-SyncJson $backupPath ([ordered]@{Environment=$Context.Environment;DatabaseId=$Context.DatabaseId;DataSourceId=$Context.DataSourceId;PageId=$Plan.PageId;AssetId=(Get-NotionPropertyText $latest.Page 'ID Patrimonial');Timestamp=[DateTimeOffset]::UtcNow.ToString('o');LastEditedTime=$latest.Page.last_edited_time;AffectedProperties=@($Plan.Payload.properties.Keys);Properties=$latest.Page.properties;PlanHash=$Plan.ConfirmationCode}) -NewOnly
        } catch {return New-SyncState 'BackupFailed' 'Backup não pôde ser gravado; atualização bloqueada.'}
        # Reconsultar após o I/O do backup para reduzir a janela de concorrência.
        $latest=Get-NotionPage $Context ([guid]$Plan.PageId)
        if ($latest.State -ne 'Ready') {return $latest}
        if ((Get-PageSignature $latest.Page) -ne $Plan.BaseSignature) {return New-SyncState 'ConcurrentChange' 'Registro mudou durante a geração do backup.'}
    }
    $journal=[ordered]@{Environment=$Context.Environment;DatabaseId=$Context.DatabaseId;DataSourceId=$Context.DataSourceId;AssetId=$Plan.AssetId;Operation=$Plan.Operation;PageId=$Plan.PageId;Timestamp=[DateTimeOffset]::UtcNow.ToString('o');PlanHash=$Plan.ConfirmationCode;Status='Pending';Payload=$Plan.Payload;BackupPath=$backupPath;RetryNotBefore='';ProcessedPlanHashes=@()}
    $journal.RegistrationHistory=@();$journal.Reregistrations=@();$journal.ReregistrationAuthorization=$reregistration
    $lock=$null
    try {
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($journalPath))
        $lock=New-Object IO.FileStream(($journalPath+'.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::Write,[IO.FileShare]::None)
        # Revalidar o diário depois de obter o lock: outro processo pode ter concluído o mesmo plano.
        if ([IO.File]::Exists($journalPath)) {
            $previous=[IO.File]::ReadAllText($journalPath) | ConvertFrom-Json -ErrorAction Stop
            $gate=Get-AttemptGate $previous $Plan $reregistrationAllowed
            if($gate){$lock.Dispose();return New-SyncState $gate 'Operação anterior bloqueia o plano; reconciliar ou revisar conforme o estado.'}
            $journal.ProcessedPlanHashes=Get-ProcessedPlanHashes $previous
            $journal.Reregistrations=Get-NotionField $previous 'Reregistrations' @()
            if($reregistrationAllowed){$journal.RegistrationHistory=Save-RegistrationJournalHistory $Context $journalPath $previous $reregistration}
            else{$journal.RegistrationHistory=Get-NotionField $previous 'RegistrationHistory' @()}
            Write-SyncJson $journalPath $journal
        } else {Write-SyncJson $journalPath $journal -NewOnly}
    } catch { if($lock){$lock.Dispose()}; return New-SyncState 'JournalFailed' 'Não foi possível reservar o diário; escrita bloqueada.' }
    if (-not $lock) {return New-SyncState 'JournalFailed' 'Não foi possível reservar a operação.'}
    try {
        $method=if($Plan.Operation -eq 'Create'){'POST'}else{'PATCH'}
        $path=if($Plan.Operation -eq 'Create'){'/pages'}else{'/pages/'+$Plan.PageId}
        $response=Invoke-NotionRequest $Context $method $path $Plan.Payload -AllowWrite
        if ($response.State -ne 'Success') {
            $journal.Status=if($response.State -eq 'Uncertain'){'Uncertain'}else{'Rejected'}
            if($response.State -eq 'RateLimited'){$journal.RetryNotBefore=[DateTimeOffset]::UtcNow.AddSeconds($response.RetryAfterSeconds).ToString('o')}
            try {Write-SyncJson $journalPath $journal} catch { }
            Write-SyncEvent $Context 'ApiFailure' 'Failed'
            if ($response.State -eq 'Uncertain') {
                $reconciliation=Find-NotionEquipment $Context $Plan.EffectiveInventory
                return [pscustomobject]@{State='Uncertain';Message='Resultado incerto; reenvio bloqueado. Pesquisa de reconciliação somente de leitura executada.';Reconciliation=$reconciliation.State;JournalPath=$journalPath;BackupPath=$backupPath}
            }
            return $response
        }
        $pageId=[string](Get-NotionField $response.Data 'id' '')
        $parsed=[guid]::Empty
        if (-not [guid]::TryParse($pageId,[ref]$parsed)) { $verification=$null }
        else { $journal.PageId=$pageId; $verification=Get-NotionPage $Context $parsed }
        $verified=$null -ne $verification -and $verification.State -eq 'Ready' -and (Test-PageMatchesPayload $verification.Page $Plan.Payload $Context)
        if($verified -and $reregistration -and $pageId -in @($reregistration.PriorRecords | ForEach-Object {$_.PageId})){$verified=$false}
        if ($verified -and $Plan.Operation -eq 'Update') {
            if($pageId -ne $Plan.PageId){$verified=$false}
            foreach ($definition in (Get-NotionDefinitions $Context)) {
                if(-not $Plan.Payload.properties.Contains($definition.Id) -and (Get-PropertySignature $Plan.BasePage $definition) -ne (Get-PropertySignature $verification.Page $definition)){$verified=$false}
            }
        }
        $journal.Status=if($verified){'Completed'}else{'Uncertain'}
        if($verified){$journal.ProcessedPlanHashes=Get-ProcessedPlanHashes $journal;Add-CompletedReregistration $journal}
        try {Write-SyncJson $journalPath $journal} catch {return New-SyncState 'Uncertain' 'Escrita enviada, mas o diário não pôde ser finalizado. Não repetir; reconciliar.'}
        if (-not $verified) {Write-SyncEvent $Context 'Verification' 'Failed';return [pscustomobject]@{State='VerificationFailed';Message='Escrita enviada, verificação inconclusiva/divergente; nenhum rollback ou reenvio automático.';PageId=$pageId;BackupPath=$backupPath;JournalPath=$journalPath}}
        Write-SyncEvent $Context $(if($Plan.Operation -eq 'Create'){'Create'}else{'Update'}) 'Success'
        [pscustomobject]@{State='Completed';Message='Operação confirmada e verificada por nova consulta.';PageId=$pageId;BackupPath=$backupPath;JournalPath=$journalPath;VerifiedPage=$verification.Page;VerifiedAt=[DateTimeOffset]::UtcNow.ToString('o');VerifiedProperties=@($Plan.Changes | ForEach-Object {$_.Property})}
    } catch {return New-SyncState 'Uncertain' 'Falha após reserva da operação. Resultado pode ser incerto; não repetir, reconciliar.'}
    finally {if($lock){$lock.Dispose()}}
}

function Resolve-NotionSyncAttempt {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Inventory,[Collections.IDictionary]$Overrides=@{},[switch]$ConfirmReview)
    if(-not (Test-NotionContextEnvironment $Context)){return New-SyncState 'EnvironmentMismatch' 'Contexto de destino inválido.'}
    $review=Get-ReviewedInventory $Inventory $Overrides $ConfirmReview.IsPresent
    if($review.State -ne 'Ready'){return $review}
    $effective=$review.Inventory
    $path=Get-SyncJournalPath $Context $effective.Identity.AssetId
    if (-not [IO.File]::Exists($path)) {return New-SyncState 'NoAttempt' 'Nenhuma tentativa local registrada.'}
    $lock=$null
    try {
        $lock=New-Object IO.FileStream(($path+'.lock'),[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::Write,[IO.FileShare]::None)
        $journal=[IO.File]::ReadAllText($path) | ConvertFrom-Json -ErrorAction Stop
        if((Get-NotionField $journal 'Environment' 'Producao') -cne $Context.Environment -or (Get-NotionField $journal 'DataSourceId' '30426f20-6924-80e6-aa7a-000b5a14ac44') -ne $Context.DataSourceId -or (Get-NotionField $journal 'DatabaseId' '30426f20-6924-8052-b198-d9be73be8655') -ne $Context.DatabaseId){return New-SyncState 'EnvironmentMismatch' 'Diário pertence a outro destino; revisão manual obrigatória.'}
        $retired=Get-RetiredRegistrationIds $journal
        $reregistration=Get-NotionField $journal 'ReregistrationAuthorization'
        if($reregistration){$retired=@($retired)+@($reregistration.PriorRecords|ForEach-Object {$_.PageId})}
        $found=Find-NotionEquipment $Context $effective -RetiredPageIds $retired
        if ($found.State -ne 'Existing') {return [pscustomobject]@{State='Uncertain';Message='Pesquisa não resolveu a tentativa; nenhuma escrita liberada.';SearchState=$found.State}}
        $read=Get-NotionPage $Context ([guid]$found.Matches[0].id)
        $payload=@{properties=[ordered]@{}}
        foreach ($entry in $journal.Payload.properties.PSObject.Properties) { $payload.properties[$entry.Name]=@{}; foreach($body in $entry.Value.PSObject.Properties){$payload.properties[$entry.Name][$body.Name]=$body.Value} }
        if ($read.State -ne 'Ready' -or -not (Test-PageMatchesPayload $read.Page $payload $Context) -or ($journal.Operation -eq 'Update' -and $journal.PageId -ne $read.Page.id)) {return New-SyncState 'Uncertain' 'Registro encontrado diverge da tentativa; revisão manual necessária.'}
        $journal.Status='Completed';$journal.PageId=$read.Page.id
        $journal | Add-Member -NotePropertyName ProcessedPlanHashes -NotePropertyValue (Get-ProcessedPlanHashes $journal) -Force
        Add-CompletedReregistration $journal
        Write-SyncJson $path $journal
        [pscustomobject]@{State='Reconciled';Message='Tentativa conciliada por leitura; nenhuma escrita no Notion.';PageId=$read.Page.id}
    } catch {New-SyncState 'Uncertain' 'Não foi possível reconciliar o diário local; nenhuma tentativa liberada.'}
    finally {if($lock){$lock.Dispose()}}
}
# ---- fim Sincronizacao.psm1 ----

# ---- início Sincronizacao.Recadastro.ps1 ----
# Parte interna do módulo Sincronizacao; reutiliza transporte, hash e validações.
function Get-RegistrationJournalHash([string]$Path) { (Get-FileHash -LiteralPath $Path -Algorithm SHA256 -ErrorAction Stop).Hash.ToLowerInvariant() }

function Add-CompletedReregistration($Journal) {
    $authorization=Get-NotionField $Journal 'ReregistrationAuthorization'
    if(-not $authorization){return}
    $events=Get-NotionField $Journal 'Reregistrations' @()
    if($events -isnot [array] -or $events.Count -ge 1000){throw 'Histórico de recadastros inválido ou cheio.'}
    if(@($events|Where-Object {$_.PlanHash -eq $Journal.PlanHash}).Count -eq 0){
        $events+=@([pscustomobject]@{PageId=$Journal.PageId;PreviousPageIds=@($authorization.PriorRecords|ForEach-Object {$_.PageId});AuthorizationId=$authorization.AuthorizationId;Timestamp=[DateTimeOffset]::UtcNow.ToString('o');PlanHash=$Journal.PlanHash})
    }
    if($Journal -is [Collections.IDictionary]){$Journal['Reregistrations']=$events}else{$Journal | Add-Member -NotePropertyName Reregistrations -NotePropertyValue $events -Force}
}

function Get-RetiredRegistrationIds($Journal) {
    if($null -eq $Journal){return ,@()}
    $history=Get-NotionField $Journal 'RegistrationHistory' @()
    if($history -isnot [array] -or $history.Count -gt 1000){throw 'Histórico de cadastros inválido.'}
    $ids=@(foreach($entry in $history){
        $id=[guid]::Empty
        if(-not (Get-NotionField $entry 'PageId' '') -and (Get-NotionField $entry 'Status') -eq 'Rejected' -and (Get-NotionField $entry 'Operation') -eq 'Create'){continue}
        if(-not [guid]::TryParse([string](Get-NotionField $entry 'PageId' ''),[ref]$id) -or $id -eq [guid]::Empty){throw 'Registro histórico inválido.'}
        $id.ToString()
    })
    return ,@($ids | Select-Object -Unique)
}

function Find-NotionSyncEquipment {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Inventory,$ReregistrationAuthorization=$null,[Collections.IDictionary]$Overrides=@{},[switch]$ConfirmReview)
    $review=Get-ReviewedInventory $Inventory $Overrides $ConfirmReview.IsPresent
    if($review.State -ne 'Ready'){return $review}
    $journal=Get-PreviewJournalState $Context $Inventory.Identity.AssetId
    if($journal.State -ne 'Ready'){return $journal}
    try{$retired=Get-RetiredRegistrationIds $journal.Previous}catch{return New-SyncState 'Uncertain' 'Histórico inválido; preserve o diário para conferência.'}
    if($journal.Previous -and (Get-ProcessedPlanHashes $journal.Previous).Count -gt 0){$retired+=@([string](Get-NotionField $journal.Previous 'PageId' ''))}
    if($ReregistrationAuthorization){$check=Test-RegistrationAuthorization $Context $Inventory $ReregistrationAuthorization -Overrides $Overrides -ConfirmReview:$ConfirmReview;if($check.State -ne 'Ready'){return $check};$retired=$check.RetiredPageIds}
    Find-NotionEquipment $Context $review.Inventory -RetiredPageIds $retired
}

function Get-NotionRegistrationReview {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Inventory,[Collections.IDictionary]$Overrides=@{},[switch]$ConfirmReview)
    if(-not (Test-NotionContextEnvironment $Context)){return New-SyncState 'EnvironmentMismatch' 'Destino inválido.'}
    $review=Get-ReviewedInventory $Inventory $Overrides $ConfirmReview.IsPresent
    if($review.State -ne 'Ready'){return $review}
    $effective=$review.Inventory
    $journal=Get-PreviewJournalState $Context $effective.Identity.AssetId
    if($journal.State -ne 'Ready'){return $journal}
    if(-not $journal.Previous -or (Get-ProcessedPlanHashes $journal.Previous).Count -eq 0){return New-SyncState 'Blocked' 'Não existe cadastro anterior verificado para este fluxo.'}
    try{
        $path=Get-SyncJournalPath $Context $effective.Identity.AssetId;$before=Get-RegistrationJournalHash $path
        $snapshot=[IO.File]::ReadAllText($path)|ConvertFrom-Json -ErrorAction Stop
        if((Get-SyncHash $snapshot) -cne (Get-SyncHash $journal.Previous)){return New-SyncState 'ConcurrentChange' 'O diário mudou antes da conferência; consultar novamente.'}
        $ids=Get-RetiredRegistrationIds $journal.Previous
        $current=[string](Get-NotionField $journal.Previous 'PageId' '')
        if($current){$ids+=@($current)}elseif((Get-NotionField $journal.Previous 'Status') -ne 'Rejected' -or (Get-NotionField $journal.Previous 'Operation') -ne 'Create'){throw 'PageID anterior ausente.'}
        $ids=@($ids | Select-Object -Unique)
        if($ids.Count -eq 0){throw 'Nenhum PageID histórico para conferir.'}
        $records=@(foreach($value in $ids){
            $id=[guid]::Empty
            if(-not [guid]::TryParse($value,[ref]$id) -or $id -eq [guid]::Empty){throw 'Histórico sem PageID válido.'}
            $read=Get-NotionPage $Context $id -IncludeInactive
            $record=[ordered]@{PageId=$id.ToString();State='Unavailable';StatusCode=(Get-NotionField $read 'StatusCode' 0);LastEditedTime='';Message='Consulta inconclusiva; recadastro bloqueado.'}
            if($read.State -eq 'Ready'){
                $record.StatusCode=200;$record.LastEditedTime=$read.Page.last_edited_time
                if((Get-NotionField $read.Page 'archived' $false) -or (Get-NotionField $read.Page 'in_trash' $false)){$record.State='Inactive';$record.Message='Arquivado ou na lixeira, confirmado pela API.'}
                else{$record.State='Active';$record.Message='Registro ainda ativo; recadastro bloqueado.'}
            }elseif($record.StatusCode -eq 404){$record.State='RemovalUnconfirmed';$record.Message='404 não comprova exclusão. Exige conferência independente pelo operador.'}
            [pscustomobject]$record
        })
        $found=Find-NotionEquipment $Context $effective -RetiredPageIds $ids
        if((Get-RegistrationJournalHash $path) -cne $before){return New-SyncState 'ConcurrentChange' 'O diário mudou durante a conferência.'}
        if($found.State -notin @('New','ManualReview') -or (Get-NotionField $found 'MatchCount' 0) -gt 0){
            if($found.State -in @('Existing','ManualReview')){return New-SyncState 'Conflict' 'Existe correspondência ativa; não realizar recadastro.'}
            return $found
        }
        $state=if(@($records | Where-Object {$_.State -in @('Active','Unavailable')}).Count){'RegistrationBlocked'}elseif(@($records|Where-Object {$_.State -eq 'RemovalUnconfirmed'}).Count){'RemovalReviewRequired'}else{'RegistrationReviewReady'}
        $result=[pscustomobject][ordered]@{State=$state;Message='Confira todos os registros anteriores. Nenhuma escrita foi realizada.';Environment=$Context.Environment;DatabaseId=$Context.DatabaseId;DataSourceId=$Context.DataSourceId;AssetId=$effective.Identity.AssetId;IdentityHash=(Get-SyncHash $effective.Identity);JournalHash=$before;PriorRecords=@($records);AnalyzedRecords=$found.AnalyzedRecords;MatchCount=$found.MatchCount;StatusCode=$found.StatusCode;CanAuthorize=($state -in @('RegistrationReviewReady','RemovalReviewRequired'));CheckedAt=[DateTimeOffset]::UtcNow.ToString('o');ReviewCode=''}
        $result.ReviewCode=Get-RegistrationAuthorizationHash $result
        return $result
    }catch{return New-SyncState 'Uncertain' 'Não foi possível conferir o histórico. Preserve os diários; recadastro bloqueado.'}
}

function Get-RegistrationAuthorizationHash($Authorization) {
    $map=[ordered]@{};foreach($p in $Authorization.PSObject.Properties){if($p.Name -notin @('AuthorizationCode','ReviewCode')){$map[$p.Name]=$p.Value}}
    Get-SyncHash $map
}

function New-NotionReregistrationAuthorization {
    [CmdletBinding()]
    param([Parameter(Mandatory)]$Context,[Parameter(Mandatory)]$Inventory,[Parameter(Mandatory)]$Review,[Collections.IDictionary]$Overrides=@{},[switch]$ConfirmReview,[switch]$Authorize,[string]$ReviewCode='',[string[]]$ConfirmedRemovedPageIds=@())
    $ConfirmedRemovedPageIds=@($ConfirmedRemovedPageIds|Where-Object {-not [string]::IsNullOrWhiteSpace($_)})
    if(-not $Authorize -or -not $ReviewCode -or $ReviewCode -cne (Get-NotionField $Review 'ReviewCode' '') -or (Get-RegistrationAuthorizationHash $Review) -cne $ReviewCode){return New-SyncState 'Cancelled' 'Recadastro não autorizado; nenhuma escrita.'}
    $fresh=Get-NotionRegistrationReview $Context $Inventory -Overrides $Overrides -ConfirmReview:$ConfirmReview
    if($fresh.State -notin @('RegistrationReviewReady','RemovalReviewRequired')){return $fresh}
    foreach($key in @('Environment','DatabaseId','DataSourceId','IdentityHash','JournalHash')){if((Get-NotionField $fresh $key) -cne (Get-NotionField $Review $key)){return New-SyncState 'PlanChanged' 'Conferência mudou; consultar novamente.'}}
    if((Get-SyncHash $fresh.PriorRecords) -cne (Get-SyncHash (Get-NotionField $Review 'PriorRecords'))){return New-SyncState 'PlanChanged' 'Registros anteriores mudaram; conferir novamente.'}
    $required=@($fresh.PriorRecords|Where-Object {$_.State -eq 'RemovalUnconfirmed'}|ForEach-Object {$_.PageId})
    if(@($required | Where-Object {$_ -notin $ConfirmedRemovedPageIds}).Count -gt 0 -or @($ConfirmedRemovedPageIds | Where-Object {$_ -notin $required}).Count -gt 0){return New-SyncState 'RemovalReviewRequired' '404 não comprova exclusão. Confirme independentemente cada PageID removido; falta de acesso não autoriza recadastro.'}
    $authorization=[pscustomobject][ordered]@{AuthorizationId=[guid]::NewGuid().ToString();Environment=$fresh.Environment;DatabaseId=$fresh.DatabaseId;DataSourceId=$fresh.DataSourceId;AssetId=$fresh.AssetId;IdentityHash=$fresh.IdentityHash;JournalHash=$fresh.JournalHash;PriorRecords=$fresh.PriorRecords;ConfirmedRemovedPageIds=@($ConfirmedRemovedPageIds);Authorized=$true;AuthorizedAt=[DateTimeOffset]::UtcNow.ToString('o');ExpiresAt=[DateTimeOffset]::UtcNow.AddHours(1).ToString('o');AuthorizationCode=''}
    $authorization.AuthorizationCode=Get-RegistrationAuthorizationHash $authorization
    [pscustomobject]@{State='ReregistrationAuthorized';Message='Autorizado a preparar nova prévia. A gravação ainda exige confirmação.';Authorization=$authorization}
}

function Test-RegistrationAuthorization($Context,$Inventory,$Authorization,[Collections.IDictionary]$Overrides=@{},[switch]$ConfirmReview) {
    if(-not $Authorization -or -not (Get-NotionField $Authorization 'Authorized' $false) -or (Get-RegistrationAuthorizationHash $Authorization) -cne (Get-NotionField $Authorization 'AuthorizationCode' '')){return New-SyncState 'ReregistrationRequired' 'Autorização de recadastro inválida ou ausente.'}
    $expiry=[DateTimeOffset]::MinValue
    if(-not [DateTimeOffset]::TryParse([string](Get-NotionField $Authorization 'ExpiresAt' ''),[ref]$expiry) -or $expiry -le [DateTimeOffset]::UtcNow){return New-SyncState 'ReregistrationRequired' 'Autorização expirada; conferir novamente.'}
    $fresh=Get-NotionRegistrationReview $Context $Inventory -Overrides $Overrides -ConfirmReview:$ConfirmReview
    if($fresh.State -notin @('RegistrationReviewReady','RemovalReviewRequired')){return $fresh}
    foreach($key in @('Environment','DatabaseId','DataSourceId','IdentityHash','JournalHash')){if((Get-NotionField $fresh $key) -cne (Get-NotionField $Authorization $key)){return New-SyncState 'PlanChanged' 'Autorização pertence a outra identidade, destino ou versão do diário.'}}
    if((Get-SyncHash $fresh.PriorRecords) -cne (Get-SyncHash (Get-NotionField $Authorization 'PriorRecords'))){return New-SyncState 'PlanChanged' 'Situação dos registros anteriores mudou; conferir novamente.'}
    $confirmed=Get-NotionField $Authorization 'ConfirmedRemovedPageIds' @()
    foreach($record in $fresh.PriorRecords){if($record.State -eq 'RemovalUnconfirmed' -and $record.PageId -notin $confirmed){return New-SyncState 'RemovalReviewRequired' 'Exclusão não conferida independentemente.'}}
    [pscustomobject]@{State='Ready';RetiredPageIds=@($fresh.PriorRecords|ForEach-Object {$_.PageId})}
}

function Save-RegistrationJournalHistory($Context,[string]$JournalPath,$Previous,$Authorization) {
    $hash=Get-RegistrationJournalHash $JournalPath
    if($hash -cne $Authorization.JournalHash){throw 'Diário alterado após autorização.'}
    $directory=Join-Path $Context.DataDirectory 'operacoes\historico';[void][IO.Directory]::CreateDirectory($directory)
    $archive=Join-Path $directory ($hash+'.operation.json')
    if([IO.File]::Exists($archive)){if((Get-RegistrationJournalHash $archive) -cne $hash){throw 'Histórico divergente.'}}
    else{
        # Cópia exata/exclusiva antes de reservar novo envio; nunca remover o histórico.
        $bytes=[IO.File]::ReadAllBytes($JournalPath);$stream=New-Object IO.FileStream($archive,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None)
        try{$stream.Write($bytes,0,$bytes.Length);$stream.Flush()}finally{$stream.Dispose()}
        if((Get-RegistrationJournalHash $archive) -cne $hash){throw 'Falha de integridade do histórico.'}
    }
    $history=Get-NotionField $Previous 'RegistrationHistory' @()
    return ,@($history+@([pscustomobject]@{PageId=$Previous.PageId;Status=$Previous.Status;Operation=$Previous.Operation;JournalHash=$hash;ArchiveFile=($hash+'.operation.json');PlanHash=$Previous.PlanHash;Timestamp=(Get-NotionField $Previous 'Timestamp' '');AuthorizationId=$Authorization.AuthorizationId}))
}
# ---- fim Sincronizacao.Recadastro.ps1 ----

# ---- início InventarioTI.Silent.Entry.ps1 ----
# Entrada silenciosa do bundle. Nenhuma janela, nenhum prompt.
function Write-SilentResult($Result, [int]$Code) {
    $json = $Result | ConvertTo-Json -Depth 12
    if ($json -match '(?i)(ntn_|secret_)[a-z0-9]{12,}|Bearer\s+\S+') { $json = '{"State":"OutputBlocked","Message":"Saída bloqueada por conteúdo semelhante a credencial."}'; $Code = 1 }
    [Console]::Out.WriteLine($json)
    try {
        $logDir = Join-Path (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI') 'logs'
        [void][IO.Directory]::CreateDirectory($logDir)
        $line = ([DateTimeOffset]::Now.ToString('o')) + ' silent ' + ([string]$Result.State) + ' exit=' + $Code
        [IO.File]::AppendAllText((Join-Path $logDir 'silent.jsonl'), ($line + "`r`n"), (New-Object Text.UTF8Encoding($false)))
    } catch { }
    exit $Code
}

function Get-SilentNotionToken([string]$Explicit, [string]$ConfigPath, [string]$EnvironmentName, [string]$Root) {
    $candidates = @()
    if ($Explicit) { $candidates += $Explicit }
    if ($env:INVENTARIOTI_NOTION_TOKEN) { $candidates += [string]$env:INVENTARIOTI_NOTION_TOKEN }
    foreach ($candidate in $candidates) {
        $value = ([string]$candidate).Trim()
        if ($value) { return [pscustomobject]@{ State='Configured'; Token=(ConvertTo-SecureString $value -AsPlainText -Force); Source='Parameter' } }
    }
    if (-not $ConfigPath -and $EnvironmentName -eq 'Producao' -and $script:InventarioEmbeddedNotionPrivateJson) {
        try {
            $doc = ([string]$script:InventarioEmbeddedNotionPrivateJson) | ConvertFrom-Json -ErrorAction Stop
            if ($doc.token) { return [pscustomobject]@{ State='Configured'; Token=(ConvertTo-SecureString ([string]$doc.token).Trim() -AsPlainText -Force); Source='Embedded' } }
        } catch { }
    }
    $paths = @()
    if ($ConfigPath) { $paths += $ConfigPath }
    elseif ($EnvironmentName -eq 'Producao') {
        if ($PSScriptRoot) { $paths += (Join-Path $PSScriptRoot 'config\notion.private.json'); $paths += (Join-Path (Split-Path $PSScriptRoot -Parent) 'config\notion.private.json') }
    }
    foreach ($path in $paths) {
        try {
            if (-not [IO.File]::Exists($path)) { continue }
            $doc = [IO.File]::ReadAllText($path, (New-Object Text.UTF8Encoding($false, $true))) | ConvertFrom-Json -ErrorAction Stop
            if ($doc.token -and $doc.environment -ceq 'Producao') { return [pscustomobject]@{ State='Configured'; Token=(ConvertTo-SecureString ([string]$doc.token).Trim() -AsPlainText -Force); Source='File' } }
        } catch { }
    }
    try {
        $stored = Get-NotionToken -Environment $EnvironmentName -DataDirectory $Root
        if ($stored) { return [pscustomobject]@{ State='Configured'; Token=$stored; Source='Dpapi' } }
    } catch { }
    return [pscustomobject]@{ State='MissingToken'; Token=$null; Source='' }
}

# Gravação padrão definida pelo bundle ($script:InventarioDefaultApply); -DryRun sempre impede escrita.
$silentDefaultApply = [bool](Get-Variable -Name InventarioDefaultApply -Scope Script -ValueOnly -ErrorAction SilentlyContinue)
$silentApply = ($Apply -or $silentDefaultApply) -and -not $DryRun
$exitCode = 1
$result = [ordered]@{ State='Failed'; Mode=$(if ($silentApply) { 'Apply' } else { 'DryRun' }); Environment=$Environment; ComputerName=$env:COMPUTERNAME; WindowsUser=''; CostCenter=$null; Notion=$null; Warnings=@(); Message='' }
try {
    if (-not $DataDirectory) { $DataDirectory = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'Tecnoplanta\InventarioTI' }
    $inventory = ConvertFrom-HardwareSnapshot (Get-HardwareSnapshot)
    $result.ComputerName = $inventory.ComputerName
    $result.WindowsUser = $inventory.LoggedOnUser
    $result.Warnings = @($inventory.Warnings)
    $result.Hardware = [ordered]@{ Manufacturer=$inventory.Hardware.Manufacturer; Model=$inventory.Hardware.Model; ComputerType=$inventory.Hardware.ComputerType; SerialNumber=$inventory.Identity.SerialNumber; AssetId=$inventory.Identity.AssetId }

    $credential = Get-SilentNotionToken $NotionToken $NotionConfigPath $Environment $DataDirectory
    $schema = $null; $context = $null
    if ($credential.State -eq 'Configured') {
        $context = New-NotionContext -Token $credential.Token -TimeoutSeconds $TimeoutSeconds -Environment $Environment -DataDirectory $DataDirectory
        if ($DatabaseId -and $DatabaseId -ne $context.DatabaseId) { throw 'DatabaseId informado difere do destino configurado do ambiente.' }
        if ($DataSourceId -and $DataSourceId -ne $context.DataSourceId) { throw 'DataSourceId informado difere do destino configurado do ambiente.' }
        $schema = Get-NotionSchema $context
    }

    $account = if ($CostCenterUser) { $CostCenterUser } else { $inventory.LoggedOnUser }
    $display = ''
    if (-not $CostCenterUser -and $inventory.PSObject.Properties['InteractiveUser']) { $display = [string]$inventory.InteractiveUser.DisplayName }
    $options = @()
    if ($schema -and $schema.State -eq 'Ready' -and $schema.Options.ContainsKey('CC')) { $options = @($schema.Options['CC']) }
    if ($SkipZeev) { $env:INVENTARIOTI_ZEEV_DISABLED = '1' }
    $cc = Resolve-ZeevCostCenter -Account $account -DisplayName $display -NotionOptions $options -ZeevConfigurationPath $ZeevConfigPath -BaseUrl $ZeevBaseUrl -Token $ZeevToken
    $result.CostCenter = [ordered]@{ LookupUser=$account; State=$cc.State; Code=$cc.Code; Name=$cc.Name; NotionOption=$cc.OptionName; Origin=$cc.Origin; ZeevName=$cc.ZeevName; Match=$cc.Match; Teams=@($cc.Teams); Codes=@($cc.Codes); UnmappedTeams=@($cc.UnmappedTeams); Observation=$cc.Observation; Message=$cc.Message }
    if ($schema -and $schema.State -eq 'Ready') { $result.NotionCostCenterOptions = @($options | ForEach-Object { [string]$_.name }) }

    if ($credential.State -ne 'Configured') {
        $result.State = 'NotionCredentialMissing'; $result.Message = 'Credencial do Notion ausente; coleta e CC consultados sem acesso ao Notion.'
        Write-SilentResult ([pscustomobject]$result) 1
    }
    $result.Notion = [ordered]@{ CredentialSource=$credential.Source; SchemaState=$schema.State; DataSourceId=$context.DataSourceId }
    if ($schema.State -ne 'Ready') { $result.State = $schema.State; $result.Message = 'Esquema do Notion indisponível ou incompatível.'; Write-SilentResult ([pscustomobject]$result) 1 }

    if ($CostCenterUser) { $inventory.LoggedOnUser = $CostCenterUser; if ($inventory.PSObject.Properties['InteractiveUser']) { $inventory.InteractiveUser.Account = $CostCenterUser } }
    # Modo silencioso: sem correspondência exata por serial/tag/patrimônio, cadastra novo registro,
    # ignorando candidatos de mesmo modelo sem serial (a interface continua pedindo conferência).
    # Modo silencioso: sem correspondência exata por serial/tag/patrimônio, cadastra novo registro,
    # ignorando candidatos de mesmo modelo sem serial (a interface continua pedindo conferência).
    function New-SilentPlan([hashtable]$Overrides) {
        if ($script:SilentReregistrationAuthorization) { return New-NotionSyncPlan $context $inventory -Overrides $Overrides -ConfirmNew -ReregistrationAuthorization $script:SilentReregistrationAuthorization }
        return New-NotionSyncPlan $context $inventory -Overrides $Overrides -ConfirmNew
    }
    $script:SilentReregistrationAuthorization = $null
    $silentOverrides = @{}
    $plan = New-SilentPlan $silentOverrides
    $result.Reregistration = $null
    $priorLocations = @()
    if ($plan.State -eq 'PriorRegistration') {
        # Cadastro anterior no diário local: só recadastra se a API confirmar que todos os registros anteriores estão arquivados/na lixeira.
        $review = Get-NotionRegistrationReview $context $inventory
        $priorRecords = @(foreach ($record in (Get-NotionField $review 'PriorRecords' @())) { if ($record) { $record } })
        $result.Reregistration = [ordered]@{ ReviewState=$review.State; PriorRecords=@(foreach ($record in $priorRecords) { [ordered]@{ PageId=[string]$record.PageId; State=[string]$record.State } }); Authorized=$false }
        if ($review.State -eq 'RegistrationReviewReady') {
            $authorization = New-NotionReregistrationAuthorization $context $inventory $review -Authorize -ReviewCode $review.ReviewCode
            if ($authorization.State -eq 'ReregistrationAuthorized') {
                $script:SilentReregistrationAuthorization = $authorization.Authorization
                $plan = New-SilentPlan $silentOverrides
                $result.Reregistration.Authorized = $true
                foreach ($record in $priorRecords) {
                    try { $priorPage = Get-NotionPage $context ([guid][string]$record.PageId) -IncludeInactive; if ($priorPage.State -eq 'Ready') { $loc = (Get-NotionPropertyText $priorPage.Page 'Localização').Trim(); if ($loc) { $priorLocations += $loc } } } catch { }
                }
            } else { $result.Reregistration.AuthorizationState = $authorization.State }
        }
    }
    # Padrões do modo silencioso para cadastro novo:
    # Status "Em uso"; Responsável identificado pelo usuário do Windows; Localização do cadastro anterior arquivado, se única.
    $silentDefaults = [ordered]@{}
    for ($attempt = 0; $attempt -lt 3 -and $plan.State -in @('ValidationError','PendingOption') -and (Get-NotionField $plan 'Operation' '') -eq 'Create'; $attempt++) {
        $pendingList = @(Get-NotionField $plan 'PendingOptions' @() | Where-Object { $_ })
        $added = $false
        if (@($pendingList | Where-Object { $_.Property -eq 'Status' -and $_.Reason -eq 'Required' }).Count -eq 1 -and -not $silentOverrides.ContainsKey('Status') -and @($schema.Options['Status'] | Where-Object { $_.name -ceq 'Em uso' }).Count -eq 1) { $silentOverrides['Status'] = 'Em uso'; $silentDefaults['Status'] = 'Em uso'; $added = $true }
        $respInfo = Get-NotionField $plan 'ResponsibleIdentification'
        if (@($pendingList | Where-Object { $_.Property -eq 'Responsável' -and $_.Reason -eq 'Required' }).Count -eq 1 -and -not $silentOverrides.ContainsKey('Responsible') -and $respInfo -and $respInfo.State -eq 'Matched' -and $respInfo.IdentifiedName) { $silentOverrides['Responsible'] = [string]$respInfo.IdentifiedName; $silentDefaults['Responsible'] = [string]$respInfo.IdentifiedName; $added = $true }
        $uniqueLocations = @($priorLocations | Select-Object -Unique)
        if (@($pendingList | Where-Object { $_.Property -eq 'Localização' -and $_.Reason -eq 'Required' }).Count -eq 1 -and -not $silentOverrides.ContainsKey('Location') -and $uniqueLocations.Count -eq 1 -and @($schema.Options['Localização'] | Where-Object { $_.name -ceq $uniqueLocations[0] }).Count -eq 1) { $silentOverrides['Location'] = $uniqueLocations[0]; $silentDefaults['Location'] = $uniqueLocations[0] + ' (do cadastro anterior arquivado)'; $added = $true }
        if (-not $added) { break }
        $plan = New-SilentPlan $silentOverrides
    }
    $result.SilentDefaults = $silentDefaults
    $planCostCenter = Get-NotionField $plan 'CostCenterResolution'
    if ($planCostCenter) { $result.CostCenter.PlanState = $planCostCenter.State }
    $result.Plan = [ordered]@{ State=$plan.State; Operation=[string](Get-NotionField $plan 'Operation' ''); PageId=[string](Get-NotionField $plan 'PageId' ''); Message=[string](Get-NotionField $plan 'Message' ''); Changes=@(Get-NotionField $plan 'Changes' @() | Where-Object { $_ } | ForEach-Object { [ordered]@{ Property=$_.Property; Before=$_.Before; After=$_.After; Origin=$_.Origin; ChangeType=$_.ChangeType } }); PendingOptions=@(Get-NotionField $plan 'PendingOptions' @() | Where-Object { $_ }) }
    if ($plan.State -notin @('Ready','NoChanges')) {
        $result.State = $plan.State; $result.Message = 'Plano não liberado para gravação; revisão necessária. Nenhuma escrita realizada.'
        Write-SilentResult ([pscustomobject]$result) 0
    }
    if (-not $silentApply) {
        $simulation = Invoke-NotionSyncPlan $context $plan -DryRun
        $result.State = 'DryRun'; $result.Message = 'Simulação concluída: nenhuma escrita, backup ou diário gerado no Notion.'
        $result.SimulationState = $simulation.State
        Write-SilentResult ([pscustomobject]$result) 0
    }
    if ($plan.State -eq 'NoChanges') { $result.State='NoChanges'; $result.Message='Nenhuma propriedade precisa de alteração.'; Write-SilentResult ([pscustomobject]$result) 0 }
    $execution = Invoke-NotionSyncPlan $context $plan -ConfirmationCode $plan.ConfirmationCode
    $result.State = $execution.State; $result.Message = [string](Get-NotionField $execution 'Message' '')
    $exitCode = if ($execution.State -in @('Completed','NoChanges')) { 0 } else { 1 }
    Write-SilentResult ([pscustomobject]$result) $exitCode
} catch {
    $result.State = 'Failed'
    $result.Message = 'Execução silenciosa não concluída: ' + $_.Exception.Message
    Write-SilentResult ([pscustomobject]$result) 1
}
# ---- fim InventarioTI.Silent.Entry.ps1 ----

