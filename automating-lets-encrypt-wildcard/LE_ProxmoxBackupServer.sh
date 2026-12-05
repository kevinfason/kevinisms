#!/usr/bin/env bash
#From https://kevinisms.fason.org
#This Script will remotely update the PBS certs with a LetsEncrypt Wildcard Certificate or others.
#Gemini AI was used to cleanup
#v1.0 - Initial

set -euo pipefail

# Setup Shop
PRIMARYSYSTEM='pbs'
DOMAIN='my.domain.com'
REMOTESYSTEMID='/root/.ssh/id_pbs'
REMOTEUPDATECMD='/usr/bin/systemctl'
CERTLOCATION='/path/to/certs'
CERTREMOTELOCATION='/etc/proxmox-backup'

SSH_OPTS=(-i "$REMOTESYSTEMID" -o IdentitiesOnly=yes)

# Copy certs to Proxmox Backup Server
echo "Copying certificates to ${PRIMARYSYSTEM}.${DOMAIN}..."
scp "${SSH_OPTS[@]}" "${CERTLOCATION}/fullchain.pem" "root@${PRIMARYSYSTEM}.${DOMAIN}:${CERTREMOTELOCATION}/proxy.pem"
scp "${SSH_OPTS[@]}" "${CERTLOCATION}/key.pem" "root@${PRIMARYSYSTEM}.${DOMAIN}:${CERTREMOTELOCATION}/proxy.key"

# Ensure proper ownership and permissions for PBS proxy service
ssh "${SSH_OPTS[@]}" "root@${PRIMARYSYSTEM}.${DOMAIN}" "chown root:backup ${CERTREMOTELOCATION}/proxy.pem ${CERTREMOTELOCATION}/proxy.key && chmod 640 ${CERTREMOTELOCATION}/proxy.pem ${CERTREMOTELOCATION}/proxy.key"

# Restart proxmox-backup-proxy to apply the updated certificate
echo "Restarting proxmox-backup-proxy on ${PRIMARYSYSTEM}.${DOMAIN}..."
ssh "${SSH_OPTS[@]}" "root@${PRIMARYSYSTEM}.${DOMAIN}" "${REMOTEUPDATECMD} restart proxmox-backup-proxy"

