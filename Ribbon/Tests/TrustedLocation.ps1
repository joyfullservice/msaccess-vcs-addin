<#
    TrustedLocation.ps1

    Dot-sourced helper: bail out early if the fixture is not in an Access
    Trusted Location.

    WHY THE CHECK EXISTS AT ALL
    ---------------------------
    A database opened from outside a Trusted Location runs in DISABLED mode.
    The VBA project never initialises, so Application.Run fails on a plainly
    present Public procedure and the project has no type library to read. Tests
    against such a database are not testing anything -- and they do not fail
    cleanly, they crash the caller while reading a project that never came up.

    That is a confusing enough symptom to be worth one cheap guard. It is NOT
    worth more than that: anyone working on this add-in already has the
    repository in a Trusted Location, or they could not build or run it. So
    this reports and bails, and does not try to be clever.

    IT DOES NOT ADD A TRUSTED LOCATION. Editing that registry key changes the
    security posture of the user's Office installation, and a test script has
    no business doing that. It says which folder to add.
#>

function Test-PathIsTrusted {
    param([Parameter(Mandatory)][string] $Path)

    $dir = if (Test-Path $Path -PathType Container) { $Path } else { Split-Path -Parent $Path }
    $dir = ([IO.Path]::GetFullPath($dir)).TrimEnd('\') + '\'

    # Both the ordinary and the policy-set key, since managed environments use
    # the latter and a developer there often cannot change the former.
    $roots = @('HKCU:\Software\Microsoft\Office', 'HKCU:\Software\Policies\Microsoft\Office')

    foreach ($root in $roots) {
        if (-not (Test-Path $root)) { continue }
        foreach ($ver in (Get-ChildItem $root -ErrorAction SilentlyContinue)) {
            $key = Join-Path $ver.PSPath 'Access\Security\Trusted Locations'
            if (-not (Test-Path $key)) { continue }
            foreach ($loc in (Get-ChildItem $key -ErrorAction SilentlyContinue)) {
                $p = Get-ItemProperty $loc.PSPath -ErrorAction SilentlyContinue
                if (-not $p -or -not $p.Path) { continue }

                $t = try { ([IO.Path]::GetFullPath($p.Path)).TrimEnd('\') + '\' } catch { continue }

                # A location without AllowSubfolders trusts only files sitting
                # directly in it -- a fixture one level down is not covered.
                if ($p.AllowSubfolders) {
                    if ($dir.StartsWith($t, [StringComparison]::OrdinalIgnoreCase)) { return $true }
                } elseif ($dir.Equals($t, [StringComparison]::OrdinalIgnoreCase)) {
                    return $true
                }
            }
        }
    }
    return $false
}

function Assert-PathIsTrusted {
    param(
        [Parameter(Mandatory)][string] $Path,
        [string] $Purpose = 'the fixture'
    )

    if (Test-PathIsTrusted -Path $Path) { return $true }

    $dir = if (Test-Path $Path -PathType Container) { $Path } else { Split-Path -Parent $Path }

    ''
    'NOT A TRUSTED LOCATION -- stopping before anything is measured.'
    "  $Purpose is at: $Path"
    ''
    '  Access would open it in disabled mode: no VBA runs, the project has no'
    '  type library, and every result after that is meaningless.'
    ''
    '  In Access: File > Options > Trust Center > Trust Center Settings'
    '             > Trusted Locations > Add new location...'
    "  Add:       $dir   (tick 'Subfolders of this location are also trusted')"
    ''
    return $false
}
