#From https://kevinisms.fason.org
#This PS1 script will clean out any expired Certificates such as from Lets Encrypt.
#Co-Pilot AI was used to write it
#v1.0

$store = New-Object System.Security.Cryptography.X509Certificates.X509Store("My","LocalMachine")
$store.Open("ReadWrite")

$now = Get-Date

$expired = $store.Certificates | Where-Object {
    $_.NotAfter -lt $now.AddDays(-7)
}

foreach ($cert in $expired) {
    Write-EventLog -LogName Application -Source "CertificateCleanup" -EntryType Information -EventId 1001 -Message "Removing expired certificate: $($cert.Subject) Thumbprint: $($cert.Thumbprint)"
    $store.Remove($cert)
}

$store.Close()
