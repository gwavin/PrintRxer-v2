Set-StrictMode -Version Latest

function New-PrintRxerReleaseStamp {
    Get-Date -Format 'yyyyMMdd-HHmmss'
}

function Get-PrintRxerInstallerName {
    param(
        [string]$Stamp
    )

    if ([string]::IsNullOrWhiteSpace($Stamp)) {
        $Stamp = New-PrintRxerReleaseStamp
    }

    return "printRxer-installer-$Stamp"
}

function Get-PrintRxerInstallerBundleName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$InstallerName
    )

    if ([string]::IsNullOrWhiteSpace($InstallerName)) {
        throw 'InstallerName is required.'
    }

    return "$InstallerName-bundle"
}

function Get-PrintRxerDeploymentBundleName {
    param(
        [string]$Stamp
    )

    if ([string]::IsNullOrWhiteSpace($Stamp)) {
        $Stamp = New-PrintRxerReleaseStamp
    }

    return "printRxer-deployment-bundle-$Stamp"
}
