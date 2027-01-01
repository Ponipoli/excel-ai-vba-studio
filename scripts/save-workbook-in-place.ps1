[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$WorkbookPath,
    [Parameter(Mandatory = $true)][string]$PayloadPath,
    [Parameter(Mandatory = $true)][string]$ExpectedSourceSha256,
    [Parameter(Mandatory = $true)][string]$ExpectedPayloadSha256,
    [Parameter(Mandatory = $true)][string]$ExpectedVolumeSerialNumber,
    [Parameter(Mandatory = $true)][string]$ExpectedFileId
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$MaxWorkbookBytes = 128MB
$MaxNamedStreams = 64
$MaxNamedStreamBytes = 8MB
$MaxTotalNamedStreamBytes = 32MB
$ReparsePointAttribute = 0x400

if (
    $ExpectedSourceSha256 -cnotmatch '^[0-9a-f]{64}$' -or
    $ExpectedPayloadSha256 -cnotmatch '^[0-9a-f]{64}$' -or
    $ExpectedVolumeSerialNumber -cnotmatch '^\d+$' -or
    $ExpectedFileId -cnotmatch '^\d+$'
) {
    throw 'The workbook save request contains an invalid identity or hash.'
}

Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

public sealed class WorkbookFileIdentity
{
    public uint FileAttributes { get; set; }
    public uint VolumeSerialNumber { get; set; }
    public uint NumberOfLinks { get; set; }
    public ulong FileId { get; set; }
}

public static class IdentityBoundWorkbookFile
{
    private const uint GENERIC_READ = 0x80000000;
    private const uint GENERIC_WRITE = 0x40000000;
    private const uint FILE_SHARE_READ = 0x00000001;
    private const uint FILE_SHARE_WRITE = 0x00000002;
    private const uint OPEN_EXISTING = 3;
    private const uint FILE_FLAG_OPEN_REPARSE_POINT = 0x00200000;
    private const uint FILE_FLAG_SEQUENTIAL_SCAN = 0x08000000;
    private const uint FILE_TYPE_DISK = 0x0001;

    [StructLayout(LayoutKind.Sequential)]
    private struct FILETIME
    {
        public uint LowDateTime;
        public uint HighDateTime;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BY_HANDLE_FILE_INFORMATION
    {
        public uint FileAttributes;
        public FILETIME CreationTime;
        public FILETIME LastAccessTime;
        public FILETIME LastWriteTime;
        public uint VolumeSerialNumber;
        public uint FileSizeHigh;
        public uint FileSizeLow;
        public uint NumberOfLinks;
        public uint FileIndexHigh;
        public uint FileIndexLow;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(
        string fileName,
        uint desiredAccess,
        uint shareMode,
        IntPtr securityAttributes,
        uint creationDisposition,
        uint flagsAndAttributes,
        IntPtr templateFile
    );

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(
        SafeFileHandle file,
        out BY_HANDLE_FILE_INFORMATION information
    );

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern uint GetFileType(SafeFileHandle file);

    private static SafeFileHandle Open(string path, uint access, uint shareMode)
    {
        SafeFileHandle handle = CreateFileW(
            path,
            access,
            shareMode,
            IntPtr.Zero,
            OPEN_EXISTING,
            FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_SEQUENTIAL_SCAN,
            IntPtr.Zero
        );
        if (handle.IsInvalid)
        {
            int error = Marshal.GetLastWin32Error();
            handle.Dispose();
            throw new Win32Exception(error, "The workbook could not be locked safely");
        }
        if (GetFileType(handle) != FILE_TYPE_DISK)
        {
            handle.Dispose();
            throw new IOException("The workbook is not a regular disk file.");
        }
        return handle;
    }

    public static SafeFileHandle OpenLocked(string path)
    {
        return Open(path, GENERIC_READ | GENERIC_WRITE, FILE_SHARE_READ);
    }

    public static SafeFileHandle OpenForIdentity(string path)
    {
        return Open(path, GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE);
    }

    public static WorkbookFileIdentity GetIdentity(SafeFileHandle handle)
    {
        BY_HANDLE_FILE_INFORMATION information;
        if (!GetFileInformationByHandle(handle, out information))
        {
            throw new Win32Exception(
                Marshal.GetLastWin32Error(),
                "The locked workbook identity could not be read"
            );
        }
        return new WorkbookFileIdentity {
            FileAttributes = information.FileAttributes,
            VolumeSerialNumber = information.VolumeSerialNumber,
            NumberOfLinks = information.NumberOfLinks,
            FileId = ((ulong)information.FileIndexHigh << 32) | information.FileIndexLow
        };
    }
}
'@

function Assert-LocalPathWithoutReparsePoints {
    param([string]$Path)

    $fullPath = [IO.Path]::GetFullPath($Path)
    if ($fullPath.StartsWith('\\')) {
        throw 'UNC, device, and network workbook paths are refused.'
    }
    $root = [IO.Path]::GetPathRoot($fullPath)
    if ([string]::IsNullOrWhiteSpace($root)) {
        throw "Workbook path has no local drive root: $fullPath"
    }
    $drive = [IO.DriveInfo]::new($root)
    if (
        $drive.DriveType -eq [IO.DriveType]::Network -or
        $drive.DriveType -eq [IO.DriveType]::Unknown -or
        $drive.DriveType -eq [IO.DriveType]::NoRootDirectory
    ) {
        throw "Workbook path is not on a verified local drive: $fullPath"
    }

    $current = $root
    $relative = $fullPath.Substring($root.Length)
    $parts = $relative.Split(
        [char[]]@(
            [IO.Path]::DirectorySeparatorChar,
            [IO.Path]::AltDirectorySeparatorChar
        ),
        [StringSplitOptions]::RemoveEmptyEntries
    )
    foreach ($part in $parts) {
        $current = [IO.Path]::Combine($current, $part)
        if (-not (Test-Path -LiteralPath $current)) {
            throw "Workbook path disappeared during save: $current"
        }
        $item = Get-Item -LiteralPath $current -Force
        if (($item.Attributes -band [IO.FileAttributes]::ReparsePoint) -ne 0) {
            throw "Symbolic links, junctions, and reparse points are refused: $current"
        }
    }
    return $fullPath
}

function Assert-ExpectedIdentity {
    param([WorkbookFileIdentity]$Identity)

    if (($Identity.FileAttributes -band $ReparsePointAttribute) -ne 0) {
        throw 'The workbook itself is a refused reparse point.'
    }
    if (($Identity.FileAttributes -band [IO.FileAttributes]::Directory) -ne 0) {
        throw 'The workbook is not a regular file.'
    }
    if ($Identity.NumberOfLinks -ne 1) {
        throw 'Workbooks with multiple hard links are refused.'
    }
    if (
        $Identity.VolumeSerialNumber.ToString() -cne
            $ExpectedVolumeSerialNumber -or
        $Identity.FileId.ToString() -cne $ExpectedFileId
    ) {
        throw 'The workbook path no longer identifies the file loaded by the editor.'
    }
}

function Assert-PathStillIdentifiesLockedWorkbook {
    param([string]$Path)

    $pathHandle = $null
    try {
        $pathHandle = [IdentityBoundWorkbookFile]::OpenForIdentity($Path)
        Assert-ExpectedIdentity (
            [IdentityBoundWorkbookFile]::GetIdentity($pathHandle)
        )
    }
    finally {
        if ($null -ne $pathHandle) {
            $pathHandle.Dispose()
        }
    }
}

function Get-BytesSha256 {
    param([byte[]]$Bytes)

    $sha256 = [Security.Cryptography.SHA256]::Create()
    try {
        return [BitConverter]::ToString(
            $sha256.ComputeHash($Bytes)
        ).Replace('-', '').ToLowerInvariant()
    }
    finally {
        $sha256.Dispose()
    }
}

function Read-LockedStreamBytes {
    param([IO.FileStream]$Stream)

    if ($Stream.Length -lt 0 -or $Stream.Length -gt $MaxWorkbookBytes) {
        throw "Workbook exceeds the $MaxWorkbookBytes-byte save limit."
    }
    $length = [int]$Stream.Length
    $bytes = [byte[]]::new($length)
    $Stream.Position = 0
    $offset = 0
    while ($offset -lt $length) {
        $read = $Stream.Read($bytes, $offset, $length - $offset)
        if ($read -eq 0) {
            throw 'Workbook ended while the locked handle was being read.'
        }
        $offset += $read
    }
    return ,$bytes
}

function Write-LockedStreamBytes {
    param(
        [IO.FileStream]$Stream,
        [byte[]]$Bytes
    )

    $Stream.Position = 0
    if ($Bytes.Length -gt 0) {
        $Stream.Write($Bytes, 0, $Bytes.Length)
    }
    $Stream.SetLength($Bytes.Length)
    $Stream.Flush($true)
}

function Get-AclState {
    param([string]$Path)

    $sections = [Security.AccessControl.AccessControlSections]::Access -bor
        [Security.AccessControl.AccessControlSections]::Owner -bor
        [Security.AccessControl.AccessControlSections]::Group
    $acl = Get-Acl -LiteralPath $Path
    return $acl.GetSecurityDescriptorSddlForm($sections)
}

function Get-NamedStreamState {
    param([string]$Path)

    $streamItems = @(Get-Item -LiteralPath $Path -Stream * -Force)
    if ($streamItems.Count -gt ($MaxNamedStreams + 1)) {
        throw "Workbook has more than $MaxNamedStreams alternate data streams."
    }
    [long]$totalBytes = 0
    $states = [Collections.Generic.List[string]]::new()
    foreach ($streamItem in $streamItems) {
        $streamName = [string]$streamItem.Stream
        if ($streamName -in @('$DATA', ':$DATA')) {
            continue
        }
        if ($streamName.EndsWith(':$DATA', [StringComparison]::OrdinalIgnoreCase)) {
            $streamName = $streamName.Substring(0, $streamName.Length - 6)
        }
        if (
            [string]::IsNullOrWhiteSpace($streamName) -or
            $streamName.Length -gt 255 -or
            $streamName -match '[:\\/*?"<>|\x00-\x1f\x7f]'
        ) {
            throw 'Workbook contains an invalid alternate data stream name.'
        }
        $streamPath = "${Path}:$streamName"
        $stream = [IO.File]::Open(
            $streamPath,
            [IO.FileMode]::Open,
            [IO.FileAccess]::Read,
            [IO.FileShare]::ReadWrite
        )
        try {
            if ($stream.Length -lt 0 -or $stream.Length -gt $MaxNamedStreamBytes) {
                throw "Alternate data stream exceeds the $MaxNamedStreamBytes-byte limit."
            }
            $totalBytes += $stream.Length
            if ($totalBytes -gt $MaxTotalNamedStreamBytes) {
                throw 'Workbook alternate data streams exceed the aggregate limit.'
            }
            $sha256 = [Security.Cryptography.SHA256]::Create()
            try {
                $hash = [BitConverter]::ToString(
                    $sha256.ComputeHash($stream)
                ).Replace('-', '').ToLowerInvariant()
            }
            finally {
                $sha256.Dispose()
            }
            [void]$states.Add("$streamName|$($stream.Length)|$hash")
        }
        finally {
            $stream.Dispose()
        }
    }
    return (($states.ToArray() | Sort-Object) -join "`n")
}

function Get-MetadataState {
    param([string]$Path)

    Assert-PathStillIdentifiesLockedWorkbook $Path
    $acl = Get-AclState $Path
    $namedStreams = Get-NamedStreamState $Path
    Assert-PathStillIdentifiesLockedWorkbook $Path
    return [PSCustomObject]@{
        Acl = $acl
        NamedStreams = $namedStreams
    }
}

$workbookFullPath = Assert-LocalPathWithoutReparsePoints $WorkbookPath
$payloadFullPath = [IO.Path]::GetFullPath($PayloadPath)
$payloadItem = Get-Item -LiteralPath $payloadFullPath -Force
if (
    $payloadItem.PSIsContainer -or
    $payloadItem.Length -lt 0 -or
    $payloadItem.Length -gt $MaxWorkbookBytes
) {
    throw "Workbook payload exceeds the $MaxWorkbookBytes-byte save limit."
}
$payloadBytes = [IO.File]::ReadAllBytes($payloadFullPath)
if ((Get-BytesSha256 $payloadBytes) -cne $ExpectedPayloadSha256) {
    throw 'Workbook payload changed before the identity-bound write.'
}

$sourceHandle = $null
$sourceStream = $null
$originalBytes = $null
$writeStarted = $false
try {
    $sourceHandle = [IdentityBoundWorkbookFile]::OpenLocked($workbookFullPath)
    $sourceStream = [IO.FileStream]::new(
        $sourceHandle,
        [IO.FileAccess]::ReadWrite,
        1MB,
        $false
    )
    Assert-ExpectedIdentity (
        [IdentityBoundWorkbookFile]::GetIdentity($sourceHandle)
    )
    Assert-LocalPathWithoutReparsePoints $workbookFullPath | Out-Null
    Assert-PathStillIdentifiesLockedWorkbook $workbookFullPath

    $originalBytes = Read-LockedStreamBytes $sourceStream
    if ((Get-BytesSha256 $originalBytes) -cne $ExpectedSourceSha256) {
        throw 'The workbook content changed after it was loaded by the editor.'
    }
    $metadataBefore = Get-MetadataState $workbookFullPath

    # The handle denies write and delete sharing. Recheck its identity and the
    # path immediately before changing only this handle's default data stream.
    Assert-ExpectedIdentity (
        [IdentityBoundWorkbookFile]::GetIdentity($sourceHandle)
    )
    Assert-LocalPathWithoutReparsePoints $workbookFullPath | Out-Null
    Assert-PathStillIdentifiesLockedWorkbook $workbookFullPath

    $writeStarted = $true
    Write-LockedStreamBytes $sourceStream $payloadBytes

    Assert-ExpectedIdentity (
        [IdentityBoundWorkbookFile]::GetIdentity($sourceHandle)
    )
    $savedBytes = Read-LockedStreamBytes $sourceStream
    if ((Get-BytesSha256 $savedBytes) -cne $ExpectedPayloadSha256) {
        throw 'The locked workbook did not retain the complete save payload.'
    }
    Assert-LocalPathWithoutReparsePoints $workbookFullPath | Out-Null
    $metadataAfter = Get-MetadataState $workbookFullPath
    if (
        $metadataAfter.Acl -cne $metadataBefore.Acl -or
        $metadataAfter.NamedStreams -cne $metadataBefore.NamedStreams
    ) {
        throw 'Workbook ACL or alternate data streams changed during save.'
    }

    [PSCustomObject]@{
        sourceSha256 = $ExpectedPayloadSha256
        volumeSerialNumber = $ExpectedVolumeSerialNumber
        fileId = $ExpectedFileId
        linkCount = '1'
    } | ConvertTo-Json -Compress
}
catch {
    $saveError = $_
    if ($writeStarted -and $null -ne $sourceStream -and $null -ne $originalBytes) {
        try {
            Write-LockedStreamBytes $sourceStream $originalBytes
            $restoredBytes = Read-LockedStreamBytes $sourceStream
            if ((Get-BytesSha256 $restoredBytes) -cne $ExpectedSourceSha256) {
                throw 'The original workbook hash was not restored.'
            }
        }
        catch {
            throw (
                'Workbook save failed and the locked-handle rollback also failed: ' +
                $saveError.Exception.Message + '; rollback: ' + $_.Exception.Message
            )
        }
    }
    throw $saveError
}
finally {
    if ($null -ne $sourceStream) {
        $sourceStream.Dispose()
    }
    elseif ($null -ne $sourceHandle) {
        $sourceHandle.Dispose()
    }
}
