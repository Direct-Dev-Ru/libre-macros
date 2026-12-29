set -eu

CERT=macro-signing-cert.pem
KEY=macro-signing-key.pem
P12=macro-signing-cert.p12

test -r "$CERT" -a -r "$KEY" -a -r "$P12"

echo "Certificate:"
openssl x509 -in "$CERT" -noout -subject -issuer -serial -dates -fingerprint -sha256

echo
echo "Certificate extensions:"
openssl x509 -in "$CERT" -noout -text |
grep -A4 -E 'X509v3 Key Usage|X509v3 Extended Key Usage|X509v3 Basic Constraints'

echo
echo "Certificate public-key hash:"
openssl x509 -in "$CERT" -pubkey -noout |
openssl pkey -pubin -outform DER |
sha256sum

echo "Private-key public-key hash:"
openssl pkey -in "$KEY" -pubout -outform DER |
sha256sum

echo
echo "PKCS#12 certificate:"
openssl pkcs12 -in "$P12" -clcerts -nokeys |
openssl x509 -noout -subject -issuer -serial -dates -fingerprint -sha256

echo
echo "PKCS#12 certificate extensions:"
openssl pkcs12 -in "$P12" -clcerts -nokeys |
openssl x509 -text -noout |
grep -A4 -E 'X509v3 Key Usage|X509v3 Extended Key Usage|X509v3 Basic Constraints'

echo
echo "Certificate self-signature:"
openssl x509 -in "$CERT" -noout -checkend 0

echo
echo "Private key check:"
openssl pkey -in "$KEY" -check -noout

echo
echo "Matching certificate and private key:"
test "$(openssl x509 -in "$CERT" -pubkey -noout | openssl pkey -pubin -outform DER | sha256sum | awk '{print $1}')" = "$(openssl pkey -in "$KEY" -pubout -outform DER | sha256sum | awk '{print $1}')" &&
echo "MATCH: certificate and private key belong together" ||
{ echo "ERROR: certificate and private key do not match"; exit 1; }

echo
echo "Required result: Key Usage should contain Digital Signature; certificate and private-key hashes must match."