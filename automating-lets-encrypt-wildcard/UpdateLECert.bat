:: From https://kevinisms.fason.org
:: This is a simple wrapper for the PS1 scripts to perform the following
:: Import the PFX file generated from OPENSSL over on Linux such as TrueNAS
:: Change RDP to use the imported cert
:: Remove any expired Personal Machine certs

ECHO Importing LE Certificate
powershell.exe -ExecutionPolicy Bypass -File "\\path\to\import-machine-pfx.ps1" -PfxPath "\\path\to\%COMPUTERNAME%.pfx" -Password "mypassword_from_openssl_Cmd"
ECHO Linking to Remote Desktop Service
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "\\path\to\Update-RdpCertificate.ps1" >> "\path\to\RdpUpdateLog_%COMPUTERNAME%.txt" 2>&1
