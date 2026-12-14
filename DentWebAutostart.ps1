<#
.SYNOPSIS
  덴트웹(DentWeb)을 로그온 시 자동 실행하도록 작업 스케줄러 작업을 등록/해제합니다.

.DESCRIPTION
  - 트리거: 로그온할 때 (기본 30초 지연)
  - 권한: 가장 높은 수준의 권한으로 실행
  - 실행 시간 제한 없음 (기본값 72시간이면 덴트웹이 강제 종료되므로 꺼 둠)
  - 덴트웹 경로는 기존 바로가기(시작프로그램/바탕화면/시작메뉴)와 흔한 설치 폴더에서 자동 탐색
  - 관리자 권한 PowerShell에서 실행해야 합니다. (같은 폴더의 .bat 파일을 더블클릭하면 자동으로 관리자 권한 요청)

.EXAMPLE
  .\DentWebAutostart.ps1                                   # 자동 탐색 후 등록
  .\DentWebAutostart.ps1 -RemoveStartupShortcut            # 등록 + 기존 시작프로그램 덴트웹 바로가기 삭제
  .\DentWebAutostart.ps1 -ExePath "D:\DentWeb\DentWeb.exe"  # 경로 직접 지정
  .\DentWebAutostart.ps1 -AllUsers                         # 이 PC의 모든 사용자 로그온 시 실행
  .\DentWebAutostart.ps1 -Uninstall -RestoreStartupShortcut # 작업 삭제 + 백업한 바로가기 복원
  .\DentWebAutostart.ps1 -Status                           # 현재 등록 상태 확인
#>
[CmdletBinding()]
param(
    [string]$ExePath,
    [string]$Arguments,
    [int]$DelaySeconds = 30,
    [string]$UserName,
    [switch]$AllUsers,
    [switch]$RemoveStartupShortcut,
    [switch]$Uninstall,
    [switch]$RestoreStartupShortcut,
    [switch]$Status,
    [switch]$RunNow
)

$ErrorActionPreference = 'Stop'
$TaskName   = 'DentWeb 자동 실행'
$TaskPath   = '\Clinic\'
$DataDir    = Join-Path $env:ProgramData 'DentWebAutostart'
$BackupDir  = Join-Path $DataDir 'startup-backup'
$NamePattern = '(?i)dent\s*web|덴트웹'

function Write-Ok($m)   { Write-Host "[OK]   $m" -ForegroundColor Green }
function Write-Info($m) { Write-Host "[..]   $m" -ForegroundColor Cyan }
function Write-Warn2($m){ Write-Host "[주의] $m" -ForegroundColor Yellow }
function Write-Err($m)  { Write-Host "[실패] $m" -ForegroundColor Red }

# ---------- 관리자 권한 확인 ----------
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) {
    Write-Err '관리자 권한으로 실행해야 합니다. 같은 폴더의 .bat 파일을 더블클릭하거나, PowerShell을 "관리자 권한으로 실행"한 뒤 다시 실행하세요.'
    exit 1
}

# ---------- 대상 사용자 결정 ----------
# 관리자 계정으로 UAC 승인한 경우에도, 실제 화면에 로그인한 사용자를 기본 대상으로 삼는다.
function Get-TargetUser {
    if ($UserName) { return $UserName }
    try {
        $u = (Get-CimInstance Win32_ComputerSystem).UserName
        if ($u) { return $u }
    } catch {}
    return "$env:USERDOMAIN\$env:USERNAME"
}

function Get-UserProfilePath([string]$account) {
    try {
        $sid = (New-Object Security.Principal.NTAccount($account)).Translate([Security.Principal.SecurityIdentifier]).Value
        $p = Get-CimInstance Win32_UserProfile -Filter "SID='$sid'" -ErrorAction SilentlyContinue
        if ($p) { return $p.LocalPath }
    } catch {}
    return $env:USERPROFILE
}

$TargetUser    = Get-TargetUser
$TargetProfile = Get-UserProfilePath $TargetUser

# ---------- 바로가기 관련 ----------
$Shell = New-Object -ComObject WScript.Shell

function Get-StartupFolders {
    @(
        (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs\Startup'),
        (Join-Path $TargetProfile 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs\Startup'),
        (Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs\Startup')
    ) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique
}

function Get-ShortcutSearchFolders {
    $list = @(Get-StartupFolders)
    $list += @(
        (Join-Path $env:PUBLIC 'Desktop'),
        (Join-Path $TargetProfile 'Desktop'),
        (Join-Path $TargetProfile 'OneDrive\Desktop'),
        (Join-Path $TargetProfile 'OneDrive\바탕 화면'),
        [Environment]::GetFolderPath('Desktop'),
        (Join-Path $env:ProgramData 'Microsoft\Windows\Start Menu\Programs'),
        (Join-Path $TargetProfile 'AppData\Roaming\Microsoft\Windows\Start Menu\Programs')
    )
    $list | Where-Object { $_ -and (Test-Path $_) } | Select-Object -Unique
}

function Read-Shortcut([string]$lnk) {
    try {
        $s = $Shell.CreateShortcut($lnk)
        [pscustomobject]@{
            Link       = $lnk
            Target     = $s.TargetPath
            Arguments  = $s.Arguments
            WorkingDir = $s.WorkingDirectory
        }
    } catch { $null }
}

# 덴트웹 관련 바로가기(이름 또는 대상 경로에 DentWeb/덴트웹 포함)
function Find-DentWebShortcuts([string[]]$folders, [switch]$Recurse) {
    foreach ($f in $folders) {
        $items = if ($Recurse) { Get-ChildItem -LiteralPath $f -Filter *.lnk -Recurse -ErrorAction SilentlyContinue }
                 else          { Get-ChildItem -LiteralPath $f -Filter *.lnk -ErrorAction SilentlyContinue }
        foreach ($i in $items) {
            $sc = Read-Shortcut $i.FullName
            if (-not $sc) { continue }
            if ($i.BaseName -match $NamePattern -or $sc.Target -match $NamePattern) { $sc }
        }
    }
}

# ---------- 실행파일 자동 탐색 ----------
function Find-DentWebExe {
    # 0) 기본 경로: Program Files\DentWeb\DentWebLauncher.exe (64비트, 32비트 폴더 순서)
    $defaults = @(
        "$env:ProgramFiles\DentWeb\DentWebLauncher.exe",
        "${env:ProgramFiles(x86)}\DentWeb\DentWebLauncher.exe",
        'C:\DentWeb\DentWebLauncher.exe'
    ) | Where-Object { $_ -match '^[A-Za-z]:' } | Select-Object -Unique
    foreach ($p in $defaults) {
        if (Test-Path -LiteralPath $p) {
            Write-Ok "기본 경로에서 찾음: $p"
            return [pscustomobject]@{ Link = $null; Target = $p; Arguments = ''; WorkingDir = (Split-Path $p) }
        }
    }
    Write-Warn2 '기본 경로에 DentWebLauncher.exe 가 없습니다. 확인한 경로:'
    $defaults | ForEach-Object { Write-Host "         $_" }
    Write-Warn2 '다른 방법(기존 바로가기, 설치 폴더 검색)으로 찾습니다. 아래에 찾은 경로가 맞는지 꼭 확인하세요.'

    # 1) 기존 바로가기에서 대상 경로 가져오기 (직원들이 실제로 쓰는 경로이므로 가장 신뢰)
    $fromLinks = Find-DentWebShortcuts (Get-ShortcutSearchFolders) -Recurse |
        Where-Object { $_.Target -and $_.Target -match '\.exe$' -and (Test-Path -LiteralPath $_.Target) }
    if ($fromLinks) {
        $byTarget = $fromLinks | Group-Object Target
        if (@($byTarget).Count -eq 1) {
            $first = @($fromLinks)[0]
            Write-Info "기존 바로가기에서 찾음: $($first.Link)"
            return $first
        }
        Write-Warn2 '서로 다른 덴트웹 바로가기가 여러 개 있습니다:'
        $byTarget | ForEach-Object { Write-Host "         $($_.Name)" }
        Write-Warn2 '-ExePath 로 사용할 경로를 지정해 다시 실행하세요.'
        exit 2
    }

    # 2) 흔한 설치 폴더 탐색
    $roots = @()
    # 로컬 고정 디스크만 (네트워크 드라이브는 느리므로 제외)
    foreach ($d in (Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3')) {
        $root = "$($d.DeviceID)\"
        $roots += @(
            (Join-Path $root 'DentWeb'),
            (Join-Path $root 'DentWeb2'),
            (Join-Path $root 'Program Files\DentWeb'),
            (Join-Path $root 'Program Files (x86)\DentWeb')
        )
        $roots += Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match $NamePattern } | ForEach-Object FullName
    }
    $roots += Get-ChildItem 'C:\Program Files', 'C:\Program Files (x86)' -Directory -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match $NamePattern } | ForEach-Object FullName

    $exes = foreach ($r in ($roots | Where-Object { Test-Path $_ } | Select-Object -Unique)) {
        Get-ChildItem -LiteralPath $r -Filter *.exe -Recurse -Depth 2 -ErrorAction SilentlyContinue |
            Where-Object { $_.BaseName -match $NamePattern -and $_.BaseName -notmatch '(?i)unins|setup|install|update|patch|server|agent' }
    }
    $exes = @($exes | Sort-Object FullName -Unique)
    if ($exes.Count -eq 1) {
        Write-Info "설치 폴더에서 찾음: $($exes[0].FullName)"
        return [pscustomobject]@{ Link = $null; Target = $exes[0].FullName; Arguments = ''; WorkingDir = $exes[0].DirectoryName }
    }
    if ($exes.Count -gt 1) {
        Write-Warn2 '덴트웹으로 보이는 실행파일이 여러 개입니다:'
        $exes | ForEach-Object { Write-Host "         $($_.FullName)" }
        Write-Warn2 '-ExePath 로 사용할 경로를 지정해 다시 실행하세요.'
        exit 2
    }
    Write-Err '덴트웹 실행파일을 찾지 못했습니다. 바탕화면 덴트웹 아이콘 우클릭 > 속성 > "대상"의 경로를 -ExePath 로 넣어 다시 실행하세요.'
    exit 2
}

# ---------- 상태 ----------
function Show-Status {
    $t = Get-ScheduledTask -TaskPath $TaskPath -TaskName $TaskName -ErrorAction SilentlyContinue
    if (-not $t) { Write-Info '등록된 작업이 없습니다.'; return }
    $i = $t | Get-ScheduledTaskInfo
    Write-Ok "작업: $TaskPath$TaskName  (상태: $($t.State))"
    Write-Host "       실행파일 : $($t.Actions[0].Execute) $($t.Actions[0].Arguments)"
    Write-Host "       대상     : $(if ($t.Principal.GroupId) { '그룹 ' + $t.Principal.GroupId } else { $t.Principal.UserId })  / 권한: $($t.Principal.RunLevel)"
    Write-Host "       지연     : $($t.Triggers[0].Delay)"
    Write-Host "       마지막 실행: $($i.LastRunTime)  결과코드: $($i.LastTaskResult)"
}

if ($Status) { Show-Status; exit 0 }

# ---------- 해제 ----------
if ($Uninstall) {
    $t = Get-ScheduledTask -TaskPath $TaskPath -TaskName $TaskName -ErrorAction SilentlyContinue
    if ($t) {
        Unregister-ScheduledTask -TaskPath $TaskPath -TaskName $TaskName -Confirm:$false
        Write-Ok '작업 스케줄러 작업을 삭제했습니다.'
    } else {
        Write-Info '삭제할 작업이 없습니다.'
    }
    if ($RestoreStartupShortcut) {
        $map = Join-Path $BackupDir 'restore-map.csv'
        if (Test-Path $map) {
            foreach ($row in (Import-Csv $map)) {
                if ((Test-Path -LiteralPath $row.Backup) -and -not (Test-Path -LiteralPath $row.Original)) {
                    Move-Item -LiteralPath $row.Backup -Destination $row.Original
                    Write-Ok "바로가기 복원: $($row.Original)"
                }
            }
            Remove-Item $map -ErrorAction SilentlyContinue
        } else {
            Write-Info '복원할 백업 바로가기가 없습니다.'
        }
    }
    exit 0
}

# ---------- 등록 ----------
if ($ExePath) {
    if (-not (Test-Path -LiteralPath $ExePath)) { Write-Err "경로가 없습니다: $ExePath"; exit 2 }
    $found = [pscustomobject]@{ Link = $null; Target = (Resolve-Path -LiteralPath $ExePath).Path; Arguments = ''; WorkingDir = (Split-Path (Resolve-Path -LiteralPath $ExePath).Path) }
} else {
    $found = Find-DentWebExe
}
if ($PSBoundParameters.ContainsKey('Arguments')) { $found.Arguments = $Arguments }
$workDir = if ($found.WorkingDir) { $found.WorkingDir } else { Split-Path $found.Target }

Write-Info "실행파일 : $($found.Target) $($found.Arguments)"
Write-Info "작업폴더 : $workDir"

$actionArgs = @{ Execute = $found.Target; WorkingDirectory = $workDir }
if ($found.Arguments) { $actionArgs.Argument = $found.Arguments }
$action = New-ScheduledTaskAction @actionArgs

if ($AllUsers) {
    $usersGroup = (New-Object Security.Principal.SecurityIdentifier('S-1-5-32-545')).Translate([Security.Principal.NTAccount]).Value
    $trigger   = New-ScheduledTaskTrigger -AtLogOn
    $principal = New-ScheduledTaskPrincipal -GroupId $usersGroup -RunLevel Highest
    Write-Info "대상     : 이 PC의 모든 사용자 ($usersGroup)"
} else {
    $trigger   = New-ScheduledTaskTrigger -AtLogOn -User $TargetUser
    $principal = New-ScheduledTaskPrincipal -UserId $TargetUser -LogonType Interactive -RunLevel Highest
    Write-Info "대상     : $TargetUser"
}
$trigger.Delay = "PT$($DelaySeconds)S"

$settings = New-ScheduledTaskSettingsSet `
    -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit ([TimeSpan]::Zero) `
    -MultipleInstances IgnoreNew `
    -StartWhenAvailable

$task = New-ScheduledTask -Action $action -Trigger $trigger -Principal $principal -Settings $settings `
    -Description '로그온 시 덴트웹을 관리자 권한으로 자동 실행 (DentWebAutostart.ps1로 등록)'

Register-ScheduledTask -TaskPath $TaskPath -TaskName $TaskName -InputObject $task -Force | Out-Null
Write-Ok "작업 등록 완료: 작업 스케줄러 > 작업 스케줄러 라이브러리 > Clinic > $TaskName"

# 표준 사용자 계정이면 "가장 높은 권한"이어도 관리자 권한이 생기지 않음을 알림
if (-not $AllUsers) {
    try {
        $admins = (New-Object Security.Principal.SecurityIdentifier('S-1-5-32-544')).Translate([Security.Principal.NTAccount]).Value.Split('\')[-1]
        $short  = $TargetUser.Split('\')[-1]
        $isMember = Get-LocalGroupMember -Group $admins -ErrorAction Stop | Where-Object { $_.Name.Split('\')[-1] -eq $short }
        if (-not $isMember) {
            Write-Warn2 "$TargetUser 은(는) 이 PC의 관리자 그룹이 아닙니다. 덴트웹이 관리자 권한을 요구하면 실행이 안 될 수 있습니다."
        }
    } catch {}
}

# ---------- 기존 시작프로그램 바로가기 정리 ----------
$leftovers = @(Find-DentWebShortcuts (Get-StartupFolders))
if ($leftovers.Count -gt 0) {
    if ($RemoveStartupShortcut) {
        foreach ($l in $leftovers) {
            Remove-Item -LiteralPath $l.Link -Force
            Write-Ok "시작프로그램 바로가기 삭제: $($l.Link)"
        }
    } else {
        Write-Warn2 '시작프로그램 폴더에 덴트웹 바로가기가 남아 있어 두 번 실행될 수 있습니다:'
        $leftovers | ForEach-Object { Write-Host "         $($_.Link)" }
        Write-Warn2 '정리하려면 -RemoveStartupShortcut 을 붙여 다시 실행하세요. (설치 .bat은 자동으로 정리합니다)'
    }
}

if ($RunNow) {
    Start-ScheduledTask -TaskPath $TaskPath -TaskName $TaskName
    Write-Ok '지금 한 번 실행했습니다. (지연 시간은 로그온 트리거에만 적용)'
}

Show-Status
Write-Host ''
Write-Host '다음 로그온부터 적용됩니다. 해제하려면 덴트웹자동실행_해제.bat 을 실행하세요.'
