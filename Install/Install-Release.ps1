#Requires -Version 5.1
#Requires -RunAsAdministrator
[CmdletBinding()]
param(
    [Parameter(Mandatory)] [string]$ReleaseDirectory,
    [ValidatePattern('^[0-9a-fA-F]{40}$')] [string]$Thumbprint = '880D15EC20A7084AEA80EF86ED47DEEEDC6B3F70'
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $ReleaseDirectory).Path.TrimEnd('\')
$programFiles = [Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFilesX86)
if (!$programFiles) { $programFiles = [Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles) }
$target = [IO.Path]::GetFullPath((Join-Path $programFiles 'o365ComWrapper'))
if (Test-Path -LiteralPath $target) { throw ('Installation already exists; no files were overwritten. Preserve configuration and restore/unregister before replacing: ' + $target) }
$staging = [IO.Path]::GetFullPath((Join-Path $programFiles ('.incomplete-o365ComWrapper-' + [guid]::NewGuid().ToString('N'))))

function Assert-ProtectedPath {
    param([string]$Path, [switch]$Ancestor)
    $item = Get-Item -LiteralPath $Path -Force
    if ($item.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw ('Reparse point is not supported: ' + $Path) }
    $acl = Get-Acl -LiteralPath $Path
    $trusted = @('S-1-5-18', 'S-1-5-32-544', 'S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464')
    if ($acl.GetOwner([Security.Principal.SecurityIdentifier]).Value -notin $trusted) { throw ('Non-administrative owner: ' + $Path) }
    $rights = [Security.AccessControl.FileSystemRights]'Delete,DeleteSubdirectoriesAndFiles,ChangePermissions,TakeOwnership'
    if (!$Ancestor) { $rights = $rights -bor [Security.AccessControl.FileSystemRights]::Write }
    foreach ($rule in $acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier])) {
        if ($rule.PropagationFlags -band [Security.AccessControl.PropagationFlags]::InheritOnly) { continue }
        if ($rule.AccessControlType -eq 'Allow' -and ($rule.FileSystemRights -band $rights) -ne 0 -and $rule.IdentityReference.Value -notin $trusted) {
            throw ('Unprivileged write/delete access: ' + $Path)
        }
    }
}

$administrators = [Security.Principal.SecurityIdentifier]::new('S-1-5-32-544')
function New-ProtectedDirectory {
    param([string]$Path, [switch]$Root)
    if (Test-Path -LiteralPath $Path) { Assert-ProtectedPath -Path $Path; return }
    if (!$Root) { New-ProtectedDirectory -Path ([IO.Path]::GetDirectoryName($Path)) }
    $security = [Security.AccessControl.DirectorySecurity]::new()
    $security.SetOwner($administrators)
    $security.SetAccessRuleProtection([bool]$Root, $false)
    foreach ($sid in @('S-1-5-18', 'S-1-5-32-544')) {
        $identity = [Security.Principal.SecurityIdentifier]::new($sid)
        $security.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($identity, 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow'))
    }
    if ([Environment]::Version.Major -ge 5) { [IO.FileSystemAclExtensions]::Create([IO.DirectoryInfo]::new($Path), $security) }
    else { [IO.DirectoryInfo]::new($Path).Create($security) }
    Assert-ProtectedPath -Path $Path
}
for ($parent = $programFiles; $parent; $parent = [IO.Path]::GetDirectoryName($parent)) { Assert-ProtectedPath -Path $parent -Ancestor }
# Unverified staging is readable only by administrators/SYSTEM, including file ownership from creation.
New-ProtectedDirectory -Path $staging -Root
try {
    # Copy bytes into newly created, protected files. Never copy source ACLs or create junctions.
    foreach ($file in Get-ChildItem -LiteralPath $source -File -Force -Recurse) {
        if ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw ('Source link is not supported: ' + $file.FullName) }
        $relative = $file.FullName.Substring($source.Length + 1)
        $destination = [IO.Path]::GetFullPath((Join-Path $staging $relative))
        if (!$destination.StartsWith($staging + '\', [StringComparison]::OrdinalIgnoreCase)) { throw 'Copy target escaped the installation staging directory.' }
        New-ProtectedDirectory -Path ([IO.Path]::GetDirectoryName($destination))
        $fileSecurity = [Security.AccessControl.FileSecurity]::new()
        $fileSecurity.SetOwner($administrators)
        $fileSecurity.SetAccessRuleProtection($false, $false)
        foreach ($sid in @('S-1-5-18', 'S-1-5-32-544')) {
            $fileSecurity.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new([Security.Principal.SecurityIdentifier]::new($sid), 'FullControl', 'Allow'))
        }
        $sourceStream = [IO.FileStream]::new($file.FullName, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        try {
            if ([Environment]::Version.Major -ge 5) {
                $destinationStream = [IO.FileSystemAclExtensions]::Create([IO.FileInfo]::new($destination), [IO.FileMode]::CreateNew, [Security.AccessControl.FileSystemRights]::Write, [IO.FileShare]::None, 81920, [IO.FileOptions]::None, $fileSecurity)
            }
            else {
                $destinationStream = [IO.FileStream]::new($destination, [IO.FileMode]::CreateNew, [Security.AccessControl.FileSystemRights]::Write, [IO.FileShare]::None, 81920, [IO.FileOptions]::None, $fileSecurity)
            }
            try { $sourceStream.CopyTo($destinationStream); $destinationStream.Flush($true) } finally { $destinationStream.Dispose() }
        }
        finally { $sourceStream.Dispose() }
        Assert-ProtectedPath -Path $destination
    }
    # Verify the protected copy, not a mutable user-directory source.
    & (Join-Path $PSScriptRoot 'Verify-Release.ps1') -ReleaseDirectory $staging -Thumbprint $Thumbprint
    Assert-ProtectedPath -Path $staging
    # Expose only verified release contents. Descendants inherit read/execute, never write access.
    $publishedAcl = Get-Acl -LiteralPath $staging
    $publishedAcl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new([Security.Principal.SecurityIdentifier]::new('S-1-5-32-545'), 'ReadAndExecute', 'ContainerInherit,ObjectInherit', 'None', 'Allow'))
    Set-Acl -LiteralPath $staging -AclObject $publishedAcl
    $expectedParent = [IO.Path]::GetFullPath($programFiles).TrimEnd('\')
    if ([IO.Path]::GetDirectoryName($staging) -ne $expectedParent -or [IO.Path]::GetDirectoryName($target) -ne $expectedParent -or (Test-Path -LiteralPath $target)) {
        throw 'Resolved installation move paths are not the expected protected directories.'
    }
    [IO.Directory]::Move($staging, $target) # Fails if the target appeared concurrently; never nests or overwrites.
    Write-Output ('Installed without COM registration: ' + (Join-Path $target 'app/o365ComWrapper.exe'))
    Write-Output 'Run --status as the EMS standard user. Register only on the intended isolated test system.'
}
catch { Write-Warning ('Incomplete protected staging retained; no completed installation: ' + $staging); throw }
