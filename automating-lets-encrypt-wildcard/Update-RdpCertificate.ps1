#From https://kevinisms.fason.org
# This will update the cert used by RDP to the LetsEncrypt or other cert
# CoPilot AI was used to write this

$IssuerFilter = "Let's Encrypt"
$RegistryPath = "HKLM:\System\CurrentControlSet\Control\Terminal Server\WinStations\RDP-Tcp"

# 1. FIND THE NEWEST VALID CERTIFICATE
$Cert = Get-ChildItem -Path Cert:\LocalMachine\My | 
    Where-Object { ($_.Issuer -match $IssuerFilter) -and ($_.NotAfter -gt (Get-Date)) -and ($_.HasPrivateKey) } | 
    Sort-Object NotBefore -Descending | 
    Select-Object -First 1

if ($null -eq $Cert) {
    Write-Error "No valid Let's Encrypt certificate found in the Personal store."
    Exit 1
}

$CurrentThumbprint = $Cert.Thumbprint
Write-Output "Targeting Current Thumbprint: $CurrentThumbprint"


# 2. UPDATE THE REGISTRY AND RESTART REMOTE DESKTOP SERVICES
try {
    # Convert hex thumbprint string directly into a byte array
    $Length = $CurrentThumbprint.Length
    $Bytes = New-Object Byte[] ($Length / 2)
    for ($i = 0; $i -lt $Length; $i += 2) {
        $Bytes[$i / 2] = [Convert]::ToByte($CurrentThumbprint.Substring($i, 2), 16)
    }
    
    # Write to registry as a Binary type property
    Set-ItemProperty -Path $RegistryPath -Name "SSLCertificateSHA1Hash" -Value $Bytes -Type Binary -ErrorAction Stop
    Write-Output "Registry binding successfully updated."
    
    # Restart service to apply certificate context dynamically
    Restart-Service -Name "TermService" -Force
    Write-Output "Remote Desktop service restarted successfully."
} catch {
    Write-Error "Failed to update RDP binding in registry: $_"
    Exit 1
}


# 3. CLEANUP OLD LET'S ENCRYPT CERTIFICATES
Write-Output "Starting cleanup of old Let's Encrypt certificates..."

$OldCerts = Get-ChildItem -Path Cert:\LocalMachine\My | 
    Where-Object { ($_.Issuer -match $IssuerFilter) -and ($_.Thumbprint -ne $CurrentThumbprint) }

foreach ($OldCert in $OldCerts) {
    try {
        if (($OldCert.NotAfter -lt (Get-Date)) -or ($OldCert.Subject -eq $Cert.Subject)) {
            Write-Output "Removing old/expired certificate: $($OldCert.Thumbprint) | Expires: $($OldCert.NotAfter)"
            Remove-Item -Path $OldCert.PSPath -Force
        }
    } catch {
        Write-Error "Failed to remove certificate $($OldCert.Thumbprint): $_"
    }
}
Write-Output "Cleanup complete."
