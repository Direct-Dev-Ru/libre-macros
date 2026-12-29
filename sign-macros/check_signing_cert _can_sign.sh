#!/bin/sh
set -eu

if [ "$#" -ne 2 ]; then
    echo "Usage: $0 certificate.pem private-key.pem" >&2
    exit 2
fi

cert=$1
key=$2
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT HUP INT TERM

openssl x509 -in "$cert" -noout >/dev/null
openssl pkey -in "$key" -noout >/dev/null
openssl x509 -in "$cert" -noout -checkend 0 >/dev/null || {
    echo "NO: certificate is expired"
    exit 1
}

openssl x509 -in "$cert" -pubkey -noout > "$tmp/cert.pub"
openssl pkey -pubin -in "$tmp/cert.pub" -outform DER > "$tmp/cert.der"
openssl pkey -in "$key" -pubout > "$tmp/key.pub"
openssl pkey -pubin -in "$tmp/key.pub" -outform DER > "$tmp/key.der"

cmp -s "$tmp/cert.der" "$tmp/key.der" || {
    echo "NO: private key does not match certificate"
    exit 1
}

usage=$(openssl x509 -in "$cert" -noout -ext keyUsage 2>/dev/null || true)

if printf '%s\n' "$usage" | grep -qi 'X509v3 Key Usage'; then
    printf '%s\n' "$usage" | grep -Eqi 'Digital Signature|Non Repudiation' || {
        echo "NO: certificate key usage does not permit digital signatures"
        exit 1
    }
fi

echo "YES: certificate and private key can be used to sign LibreOffice documents"