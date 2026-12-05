#!/usr/bin/env bash

#From https://kevinisms.fason.org
#This Script will remotely update the PVE certs with a LetsEncrypt Wildcard Certificate or others.
# It will detect all hosts in a cluster and replicate the certs to them
#Gemini AI was used to cleanup and do cluster detection
#v1.0 - Initial
#v1.1 - Add cluster detection

set -euo pipefail

# Setup Shop
PRIMARYSYSTEM='pve'
DOMAIN='my.domain.com'
REMOTESYSTEMID='/root/.ssh/id_pve'
REMOTEUPDATECMD='/usr/bin/systemctl'
CERTLOCATION='/path/to/certs'

SSH_OPTS=(-i "$REMOTESYSTEMID" -o IdentitiesOnly=yes)

# Auto-detect all cluster nodes from /etc/pve/nodes on the primary system
mapfile -t NODES < <(ssh "${SSH_OPTS[@]}" "root@${PRIMARYSYSTEM}.${DOMAIN}" "ls -1 /etc/pve/nodes")

if [[ ${#NODES[@]} -eq 0 ]]; then
    echo "Error: No nodes found in /etc/pve/nodes on ${PRIMARYSYSTEM}.${DOMAIN}" >&2
    exit 1
fi

# Copy certs to each detected node's directory via the shared /etc/pve cluster filesystem
for NODE in "${NODES[@]}"; do
    echo "Copying certificates for ${NODE}..."
    scp "${SSH_OPTS[@]}" "$CERTLOCATION/fullchain.pem" "root@${PRIMARYSYSTEM}.${DOMAIN}:/etc/pve/nodes/${NODE}/pveproxy-ssl.pem"
    scp "${SSH_OPTS[@]}" "$CERTLOCATION/key.pem" "root@${PRIMARYSYSTEM}.${DOMAIN}:/etc/pve/nodes/${NODE}/pveproxy-ssl.key"
done

# Restart pveproxy on each detected node to apply the updated certificate
for NODE in "${NODES[@]}"; do
    echo "Restarting pveproxy on ${NODE}.${DOMAIN}..."
    ssh "${SSH_OPTS[@]}" "root@${NODE}.${DOMAIN}" "$REMOTEUPDATECMD restart pveproxy"
done
