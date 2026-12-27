'use strict';
// Certificate for app-only sign-in: create a self-signed certificate, or import a .pfx, and work
// out what Entra ID and MSAL need from it (SHA-256 and SHA-1 thumbprint, DER for upload).
const crypto = require('crypto');
const forge = require('node-forge');

const SUBJECT = 'Johnny Bravo SharePoint Cost Management';

function info(certPem) {
  const x = new crypto.X509Certificate(certPem);
  return {
    subject: x.subject.replace(/\n/g, ', '),
    validFrom: new Date(x.validFrom).toISOString(),
    validTo: new Date(x.validTo).toISOString(),
    thumbprintSha1: x.fingerprint.replace(/:/g, ''),
    thumbprintSha256: x.fingerprint256.replace(/:/g, ''),
  };
}

/** New 2048-bit RSA key and a self-signed certificate valid for `years` years. */
function generate({ years = 2, cn = SUBJECT } = {}) {
  const { privateKey, publicKey } = crypto.generateKeyPairSync('rsa', {
    modulusLength: 2048,
    publicKeyEncoding: { type: 'spki', format: 'pem' },
    privateKeyEncoding: { type: 'pkcs8', format: 'pem' },
  });
  const cert = forge.pki.createCertificate();
  cert.publicKey = forge.pki.publicKeyFromPem(publicKey);
  cert.serialNumber = '01' + crypto.randomBytes(15).toString('hex'); // positive, 16 bytes
  const now = new Date(Date.now() - 5 * 60000);
  cert.validity.notBefore = now;
  cert.validity.notAfter = new Date(now.getTime() + years * 365.25 * 86400000);
  const attrs = [{ name: 'commonName', value: cn }];
  cert.setSubject(attrs);
  cert.setIssuer(attrs);
  cert.setExtensions([
    { name: 'basicConstraints', cA: false },
    { name: 'keyUsage', digitalSignature: true, keyEncipherment: true },
    { name: 'extKeyUsage', clientAuth: true },
  ]);
  cert.sign(forge.pki.privateKeyFromPem(privateKey), forge.md.sha256.create());
  const certPem = forge.pki.certificateToPem(cert);
  return { certPem, keyPem: privateKey, ...info(certPem) };
}

/** Private key and certificate from a .pfx/.p12 file. */
function importPfx(buffer, password = '') {
  const asn1 = forge.asn1.fromDer(forge.util.createBuffer(buffer.toString('binary')));
  const p12 = forge.pkcs12.pkcs12FromAsn1(asn1, false, password || '');
  const keyBags = [
    ...(p12.getBags({ bagType: forge.pki.oids.pkcs8ShroudedKeyBag })[forge.pki.oids.pkcs8ShroudedKeyBag] || []),
    ...(p12.getBags({ bagType: forge.pki.oids.keyBag })[forge.pki.oids.keyBag] || []),
  ];
  const certBags = p12.getBags({ bagType: forge.pki.oids.certBag })[forge.pki.oids.certBag] || [];
  if (!keyBags.length || !keyBags[0].key) throw Object.assign(new Error('no private key in file'), { code: 'pfx_no_key' });
  if (!certBags.length) throw Object.assign(new Error('no certificate in file'), { code: 'pfx_no_cert' });
  const keyPem = forge.pki.privateKeyToPem(keyBags[0].key);
  // the certificate that belongs to the key
  const pub = forge.pki.setRsaPublicKey(keyBags[0].key.n, keyBags[0].key.e);
  const match = certBags.find((b) => b.cert && forge.pki.publicKeyToPem(b.cert.publicKey) === forge.pki.publicKeyToPem(pub)) || certBags[0];
  const certPem = forge.pki.certificateToPem(match.cert);
  // re-encode the key as PKCS#8 for Node/MSAL
  const pkcs8 = crypto.createPrivateKey(keyPem).export({ type: 'pkcs8', format: 'pem' });
  return { certPem, keyPem: pkcs8, ...info(certPem) };
}

/** DER bytes of the certificate (the .cer file to upload in Entra ID). */
function toDer(certPem) {
  return Buffer.from(certPem.replace(/-----[^-]+-----/g, '').replace(/\s+/g, ''), 'base64');
}

/** Base64 DER of the certificate, used as x5c so Entra ID can match it. */
function x5c(certPem) {
  return toDer(certPem).toString('base64');
}

module.exports = { generate, importPfx, toDer, x5c, info, SUBJECT };
