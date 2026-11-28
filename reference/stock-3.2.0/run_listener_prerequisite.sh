#!/bin/sh
# Copyright start
# Copyright (C) 2008 - 2026 Fortinet Inc.
# All rights reserved.
# FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
# Copyright end

# Get the current working directory
current_directory=$(pwd)
user="fsr-integrations"
group="fsr-integrations"
file_permissions=755
cert_dir_path="/listener/cert_files"

# Deployment path of certs files
cert_deployment_path=$current_directory$cert_dir_path
search_word="/location \/websocket"
# nginx conf.d directory path
file_path="/etc/nginx/conf.d/"
file_name="cyops-api.conf"

generate_self_signed_certificate() {
  ###
  # Generate certs for teams listener
  ###
  if [ ! -d "$cert_deployment_path" ]; then
    echo "Directory does not exist. Creating..."
    mkdir -p "$cert_deployment_path"
    chown "$user:$group" "$cert_deployment_path"
    chmod "$file_permissions" "$cert_deployment_path"
  fi
  openssl genrsa 2048 >ca-key.pem
  openssl req -new -x509 -nodes \
    -days 3600 \
    -key ca-key.pem \
    -subj "/C=IN/ST=MH/L=Pune/O=Fortinet/OU=FortiSOAR_Solutions/CN=fsr-ca.fortisoar.fortinet.com" \
    -out ca-cert.pem
  openssl genrsa 2048 >server-key.pem
  openssl req -new \
    -key server-key.pem \
    -days 3600 \
    -nodes \
    -subj "/C=IN/ST=MH/L=Pune/O=Fortinet/OU=FortiSOAR_Solutions/CN=registry.fortisoar.fortinet.com" \
    -out server-cert.csr
  openssl x509 -req -in server-cert.csr \
    -days 3600 -CA ca-cert.pem -CAkey ca-key.pem \
    -CAcreateserial \
    -out server-cert.pem
  openssl verify -CAfile ca-cert.pem server-cert.pem
  if [ "$1" != "" ]; then
    echo "Moving cert files to location: $1"
    mv server-cert.pem server-key.pem $1
  fi
  rm $current_directory'/server-cert.csr' $current_directory'/ca-key.pem' $current_directory'/ca-cert.pem' $current_directory'/ca-cert.srl'
  echo "Cert files generated successfully"
}

add_api_route() {
  file_path=$1
  file_name=$2
  grep "location /msteamsbot" $file_path$file_name
  if [ $? = 0 ]; then
    echo "Bot service route already exists: $file_path$file_name"
    exit 1
  fi
  if [ -f $file_path/$file_name ]; then
    sudo cp $file_path/$file_name $file_path/$file_name.ori
    sudo sed -i -e $VAR "$search_word"/'i\
    location /msteamsbot/ {\
         proxy_pass https://localhost:3978/;\
         proxy_http_version 1.1;\
         proxy_set_header Upgrade $http_upgrade;\
         proxy_set_header Connection "Upgrade";\
         proxy_set_header Host $http_host;\
#        proxy_set_header X-Real-IP $remote_addr;\
         proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;\
         proxy_set_header X-Forwarded-Proto https;\
         proxy_redirect off;\
   }' $file_path/$file_name
    echo "Bot service route added successfully"
  else
    echo "File not found: $file_path"
  fi
  # Reload nginx service after adding route successfully
  nginx -s reload
}

generate_self_signed_certificate $cert_deployment_path
add_api_route $file_path $file_name
