#!/bin/bash
set -x
#From https://kevinisms.fason.org
#This Script will remotely update the Unifi Controller certs with a LetsEncrypt Wildcard Certificate or others.
#The heavy lifting is done by GlennR script at https://glennr.nl/s/unifi-lets-encrypt
#It will scp the certs and call the above update script locally

#v1.0 - Initial

#Setup Shop
REMOTESYSTEM='unifihost.my.domain.com'
REMOTESYSTEMID='/root/.ssh/id_unifi'
#Put the above script into this location or elsewhere
REMOTEUPDATECMD='/root/CertUpdate/unifi-easy-encrypt.sh'
CERTLOCATION='/path/to/certs/*'
CERTREMOTELOCATION='/root/CertUpdate/cert'

#Copy certs to remote ESXi
ssh -i $REMOTESYSTEMID $REMOTESYSTEM "mkdir -p $CERTREMOTELOCATION"
scp -rp -i $REMOTESYSTEMID $CERTLOCATION $REMOTESYSTEM:$CERTREMOTELOCATION

#Update Certificate
ssh -i $REMOTESYSTEMID $REMOTESYSTEM chmod go+x $REMOTEUPDATECMD
ssh -i $REMOTESYSTEMID $REMOTESYSTEM $REMOTEUPDATECMD --skip --own-certificate --private-key $CERTREMOTELOCATION/key.pem --chain-certificate $CERTREMOTELOCATION/fullchain.pem

