<#
.SYNOPSIS
    Shared Office-automation helpers for the build and test scripts.

.DESCRIPTION
    Three lessons are encoded here, all of them learned the expensive way.

    1. "New-Object -ComObject Word.Application" is not "start a new Word".
       Word publishes itself in the running object table, so the call may hand
       back the instance the user already has open. Quitting it at the end of a
       script then closes their documents. Every script therefore records which
       process ids appeared when it asked for the application, and only ever
       shuts those down.

    2. Quit() does not always end the process. A COM reference held by the
       calling runtime keeps it alive, invisible, holding file locks on
       everything it touched. The next run then fails with a permission error
       that has nothing to do with permissions. Close-OfficeSession releases the
       reference, forces a collection, and - only if the process it started is
       still there afterwards - ends it.

    3. Force-killing Word while a DOCUMENT is open is a different matter
       entirely: Word remembers the file as having caused a serious error and
       the next open blocks on an invisible recovery dialog. Documents are
       therefore always closed before the session is.

    Two Office automations must never run at the same time for the same
    application, for reason 1. Assert-OfficeFree enforces that.
#>

Set-StrictMode -Version Latest

function Get-OfficeProcessIds {
    param([Parameter(Mandatory)][ValidateSet('WINWORD', 'EXCEL')][string]$ProcessName)
    return @(Get-Process -Name $ProcessName -ErrorAction SilentlyContinue |
             Select-Object -ExpandProperty Id)
}

function Assert-OfficeFree {
    param(
        [Parameter(Mandatory)][ValidateSet('WINWORD', 'EXCEL')][string]$ProcessName,
        [switch]$Force
    )
    # @(...) at the CALL SITE, not only inside the function: PowerShell unrolls a
    # returned empty array to $null, and $null.Count is an error under StrictMode.
    $pids = @(Get-OfficeProcessIds -ProcessName $ProcessName)
    if ($pids.Count -gt 0 -and -not $Force) {
        throw ("$ProcessName is already running (pid(s): $($pids -join ', ')). " +
               "Close it before running this script - automation can attach to a running " +
               "instance and shut it down underneath you. Pass -Force to proceed anyway.")
    }
}

function New-OfficeSession {
    <#
        Returns an object with:
          App        the COM Application
          OwnedPids  the process ids that appeared because of this call - the
                     only ones Close-OfficeSession is ever allowed to end
    #>
    param(
        [Parameter(Mandatory)][ValidateSet('Word.Application', 'Excel.Application')][string]$ProgId,
        [switch]$Visible
    )

    $processName = if ($ProgId -eq 'Word.Application') { 'WINWORD' } else { 'EXCEL' }
    $before = @(Get-OfficeProcessIds -ProcessName $processName)

    $app = New-Object -ComObject $ProgId
    $app.Visible = [bool]$Visible
    $app.DisplayAlerts = $false

    $after = @(Get-OfficeProcessIds -ProcessName $processName)
    $owned = @($after | Where-Object { $before -notcontains $_ })

    return [pscustomobject]@{
        App         = $app
        ProcessName = $processName
        OwnedPids   = $owned
    }
}

function Close-OfficeSession {
    param([object]$Session)

    if ($null -eq $Session) { return }

    try { $Session.App.DisplayAlerts = $true } catch { }
    try { $Session.App.Quit() }                catch { }
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Session.App) | Out-Null } catch { }

    # The runtime, not Office, is what keeps the process alive at this point.
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 400

    foreach ($processId in $Session.OwnedPids) {
        $proc = Get-Process -Id $processId -ErrorAction SilentlyContinue
        if ($proc) {
            # Safe: every document was closed before Quit, so there is nothing
            # for Office to flag as having crashed.
            Stop-Process -Id $processId -Force -ErrorAction SilentlyContinue
        }
    }
}

function Invoke-ScriptWithTimeout {
    <#
        Run a PowerShell script in a child process and give up on it after
        $TimeoutSeconds.

        This exists because a VBA project that fails to compile makes Excel
        raise a modal dialog that nobody can see and nobody can dismiss - the
        macro call then never returns. In-process there is no way back from
        that. In a child process there is: end the process, kill whatever Office
        instances it started, and report a timeout.

        Returns the child's exit code, or 124 for a timeout (the convention GNU
        timeout uses).
    #>
    param(
        [Parameter(Mandatory)][string]$ScriptPath,
        [string[]]$ScriptArgs = @(),
        [int]$TimeoutSeconds = 600,
        [ValidateSet('WINWORD', 'EXCEL')][string[]]$CleanUpProcesses = @('EXCEL', 'WINWORD')
    )

    $before = @{}
    foreach ($name in $CleanUpProcesses) { $before[$name] = @(Get-OfficeProcessIds -ProcessName $name) }

    $pwsh = (Get-Process -Id $PID).Path
    $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $ScriptPath) + $ScriptArgs
    $proc = Start-Process -FilePath $pwsh -ArgumentList $argList -PassThru -NoNewWindow

    if ($proc.WaitForExit($TimeoutSeconds * 1000)) {
        return $proc.ExitCode
    }

    Write-Warning "Timed out after $TimeoutSeconds s; ending the run."
    try { $proc.Kill($true) } catch { }

    # Anything Office started under that child is now orphaned and holding file
    # locks. Only processes that were NOT there beforehand are ended.
    foreach ($name in $CleanUpProcesses) {
        $after = @(Get-OfficeProcessIds -ProcessName $name)
        foreach ($processId in $after) {
            if ($before[$name] -notcontains $processId) {
                Stop-Process -Id $processId -Force -ErrorAction SilentlyContinue
            }
        }
    }
    return 124
}

function Get-RepoRoot {
    param([string]$ScriptRoot)
    return (Split-Path $ScriptRoot -Parent)
}

# ---------------------------------------------------------------------------
# PROJECT IDENTITY
#
# One declaration, used by both build scripts, so the name in LICENSE, the name
# on the built artefacts and the name in the documentation cannot drift apart.
# ---------------------------------------------------------------------------
$script:JdProjectName = 'Excel-Driven Job Description Generator'
$script:JdProjectAuthor = 'Sunitha S'

function Set-OoxmlProperties {
    <#
        Stamp a saved .docx / .xlsm with the project's own identity.

        WHY THIS IS NEEDED
        Word and Excel fill Author and Last author from whoever is signed in to
        Office on the machine that ran the build. Those values are written into
        docProps/core.xml and ship inside the committed artefact, so without
        this step the file records the build machine rather than the project,
        and changes identity every time somebody else rebuilds it.

        WHY NOT THROUGH THE OBJECT MODEL
        Document.BuiltInDocumentProperties is a PARAMETERIZED property backed by
        the Office DSO type library. PowerShell 7 has no interop assembly for
        it, so both $doc.BuiltInDocumentProperties('Author') and the .Item()
        form fail with "Object reference not set to an instance of an object" -
        and they fail at the point of USE, which makes it easy to write a
        silently-guarded call that never actually sets anything.

        An OOXML file is a zip. docProps/core.xml and docProps/app.xml are plain
        XML inside it. Editing them directly is deterministic, needs no running
        Office application, works identically for Word and Excel, and can be
        verified by reading the file back. Every other part of the package -
        including vbaProject.bin - is left untouched, because the archive is
        opened in Update mode and only these two entries are rewritten.
    #>
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$Title = '',
        [string]$Subject = ''
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue

    $core = @{
        'dc:creator'         = $script:JdProjectAuthor
        'cp:lastModifiedBy'  = $script:JdProjectAuthor
        'dc:title'           = $Title
        'dc:subject'         = $Subject
        'cp:keywords'        = ''
        'dc:description'     = ''
        'cp:category'        = ''
    }
    $app = @{
        'Company' = $script:JdProjectName
        'Manager' = ''
    }

    $zip = [System.IO.Compression.ZipFile]::Open($Path, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        foreach ($part in @(@{ name = 'docProps/core.xml'; map = $core },
                            @{ name = 'docProps/app.xml';  map = $app })) {

            $entry = $zip.GetEntry($part.name)
            if ($null -eq $entry) { continue }

            $reader = New-Object System.IO.StreamReader($entry.Open())
            $xml = $reader.ReadToEnd()
            $reader.Dispose()

            foreach ($tag in $part.map.Keys) {
                $value = [System.Security.SecurityElement]::Escape([string]$part.map[$tag])
                $escapedTag = [regex]::Escape($tag)
                if ($xml -match "<$escapedTag[ >]") {
                    # Existing element, empty or not: <dc:creator/> and
                    # <dc:creator>name</dc:creator> are both legal.
                    $xml = $xml -replace "<$escapedTag(\s[^>]*)?/>", "<$tag>$value</$tag>"
                    $xml = $xml -replace "<$escapedTag(\s[^>]*)?>.*?</$escapedTag>", "<$tag>$value</$tag>"
                }
            }

            $stream = $entry.Open()
            $stream.SetLength(0)
            $writer = New-Object System.IO.StreamWriter($stream, (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($xml)
            $writer.Flush()
            $writer.Dispose()
        }
    }
    finally {
        $zip.Dispose()
    }
}
