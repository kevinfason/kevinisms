#!/bin/bash
#From https://kevinisms.fason.org
#This Script will remotely update the ESXi host certs with a LetsEncrypt Wildcard Certificate or others.
#v1.0 - Initial

#Setup Shop
REMOTESYSTEM='esxi.mydomain.com'
REMOTESYSTEMID='/root/.ssh/id_esxi'
CERTLOCATION='/path/to/certs'

#Copy certs to remote ESXi
scp -i $REMOTESYSTEMID $CERTLOCATION/key.pem $REMOTESYSTEM:/etc/vmware/ssl/rui.key
scp -i $REMOTESYSTEMID $CERTLOCATION/cert.pem $REMOTESYSTEM:/etc/vmware/ssl/rui.crt
scp -i $REMOTESYSTEMID $CERTLOCATION/fullchain.pem $REMOTESYSTEM:/etc/vmware/ssl/castore.pem

#Restart Services
ssh -i $REMOTESYSTEMID $REMOTESYSTEM "/etc/init.d/hostd restart"
ssh -i $REMOTESYSTEMID $REMOTESYSTEM "/etc/init.d/vpxa restart"
#Some versions do not restart and require a start
#ssh -i $REMOTESYSTEMID $REMOTESYSTEM "/etc/init.d/vpxa start"





