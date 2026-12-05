#!/bin/bash
#From https://kevinisms.fason.org
#This is a wrapper script that will update internal server(s) with a LetsEncrypt Wildcard Certificate.
#It was written to have one server do all the work but can be adapted very easily to run on individual servers if preferred
#Additionally it can be used for other certificates besides a LetsEncrypt Wildcard
##It will get the fingerprint from the source server and localserver and if different update the certificates
#v1.0

#Use RegEx to check returned fingerprint syntax for validity
FINGERPRINT_REGEX="^([0-9A-F]{2}[:-]){31}([0-9A-F]{2})$"

#Set this to the host that directly renews the Letsencrypt such as a firewall
#Note no https protocol, just HOST:PORT
WILDCARDHOSTSERVER='OPNSENSE.my.domain.com:443'
#Set this to the local (or remote) host you want to compare with
LOCALHOSTSERVER='localhost:443'
#This is what gets the wildcard fingerprint from the initial source using above host
WILDCARDCERT=`openssl s_client -connect $WILDCARDHOSTSERVER < /dev/null 2>/dev/null | openssl x509 -fingerprint -sha256 -noout -in /dev/stdin | cut -f2 -d'='`
#This gets the certificate fingerprint from local server using above host
LOCALCERT=`openssl s_client -connect $LOCALHOSTSERVER < /dev/null 2>/dev/null | openssl x509 -fingerprint -sha256 -noout -in /dev/stdin | cut -f2 -d'='`
#Alternativly for either of the above you can use a certificate file instead by using this as basis
#LOCALCERT='openssl x509 -fingerprint -sha256 -noout -in /path/to/server.crt | cut -f2 -d'=''


#Checking that the fingerprint syntax is proper
if [[ $WILDCARDCERT =~ $FINGERPRINT_REGEX ]]
     then echo "$WILDCARDHOSTSERVER fingerprint appears legitimate"
          echo $WILDCARDCERT
     else echo "$WILDCARDHOSTSERVER fingerprint appears broken. requires attention" 
          echo $WILDCARDCERT
          #exit 1
fi


#Checking that the fingerprint syntax is proper
if [[ $LOCALCERT =~ $FINGERPRINT_REGEX ]]
     then echo "$LOCALHOSTSERVER fingerprint appears legitimate"
          echo $LOCALCERT
     else echo "$LOCALHOSTSERVER fingerprint appears broken. requires attention" 
          echo $LOCALCERT
          #exit 1
fi

if [[ "$WILDCARDCERT" = "$LOCALCERT" ]]
     then echo "Certificates match. No changes needed. Exiting"
	exit 0
     else echo "Certificates do not match. Performing updates"
        echo ""
	echo "NEW - $WILDCARDCERT"
	echo "OLD - $LOCALCERT" 
       ##########Call local and/or seperate update scripts here##########
       #TrueNAS Update
	       #/path/to/deploy_truenas.py	
       #ProxMox
	       #/path/to/LE_ProxmoxVE.sh
	       #/path/to/LE_ProxmoxBackupServer.sh
       #Whatever Else
	       /path/to/otherupdatescripts.sh
       ##########Call local and/or seperate update scripts here########## 
	echo "Update Scripts finished. Exiting"
fi
exit
