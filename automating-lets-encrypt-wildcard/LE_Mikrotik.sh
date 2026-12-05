#!/usr/bin/env bash
#From https://kevinisms.fason.org
#This Script will remotely update MikroTik switch certs with a LetsEncrypt Wildcard Certificate or others.
#CRS switches were in mind.
#Gemini AI was used to cleanup
#v1.0 - Initial
#v1.1 - Add multiple switches

set -euo pipefail

# Setup Shop
SWITCHES=('crs1' 'crs2')
DOMAIN='my.domain.com'
REMOTEUSER='admin'
REMOTESYSTEMID='/root/.ssh/id_mikrotik'
CERTLOCATION='/path/to/certs'
CERTNAME='wildcard-my-domain-net'
# Set to 'yes' when you integrate Home Assistant
# restrict api-ssl to your Home Assistant IP under /ip/service/set api-ssl address=<HA-IP>/32 on the switches for security
ENABLE_API_SSL='no'

SSH_OPTS=(-i "$REMOTESYSTEMID" -o IdentitiesOnly=yes)

for SWITCH in "${SWITCHES[@]}"; do
    TARGET="${REMOTEUSER}@${SWITCH}.${DOMAIN}"
    echo "Deploying wildcard certificate to ${SWITCH}.${DOMAIN}..."

    # 1. Upload certificate and private key to the switch
    scp "${SSH_OPTS[@]}" "${CERTLOCATION}/fullchain.pem" "${TARGET}:fullchain.pem"
    scp "${SSH_OPTS[@]}" "${CERTLOCATION}/key.pem" "${TARGET}:key.pem"

    # 2. Import into RouterOS 7 certificate store, assign to www-ssl, and clean up temp files
    ssh "${SSH_OPTS[@]}" "${TARGET}" "
        /certificate/remove [find name~\"${CERTNAME}\"]
        /certificate/import file-name=fullchain.pem name=${CERTNAME} passphrase=\"\"
        /certificate/import file-name=key.pem name=${CERTNAME} passphrase=\"\"
        /ip/service/set www-ssl certificate=${CERTNAME}.pem_0 disabled=no
        /file/remove fullchain.pem
        /file/remove key.pem
    "

    # 3. Optional: Assign certificate to api-ssl for Home Assistant
    if [[ "${ENABLE_API_SSL}" == "yes" ]]; then
        ssh "${SSH_OPTS[@]}" "${TARGET}" "/ip/service/set api-ssl certificate=${CERTNAME}.pem_0 disabled=no"
    fi
done

echo "MikroTik certificate deployment complete."

