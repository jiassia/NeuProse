# AI settings encrypted format

This is a disk format for the Electron main process and NeuProse CLI. Do not import
the codec or Windows adapter into a renderer. The codec does not read files, resolve
environment variables, use the network, or change the in-memory AI settings schemas.

## Version 1
- A previous untagged JSON object is still read as-is. Encode a raw legacy object when
  explicitly migrating without changes, to preserve unknown properties.
- The encrypted JSON envelope contains exactly `$neuproseAiSettingsVault: 1`, `cipher`
  (an algorithm/credential-store identifier), and `payload` (canonical base64).
  The ciphertext protects a NeuProse/version context prefix and the full JSON object.
- Encrypt the full object, not a list of guessed secret keys. Known credentials
  include the legacy and provider keys, custom endpoint keys, completion API keys,
  media provider and OCR keys, and search-provider keys. URLs, custom headers,
  request bodies, and future extensions can contain values that are just as private.
  An environment-variable name is retained as a reference, not looked up here.
- The marker and the combination of the deployed Windows DPAPI cipher identifier
  with a payload property are reserved; losing a marker must not downgrade the
  file to plaintext. A wrong version, malformed envelope, unavailable or different
  credential store, or authentication failure does not result in defaults or use of
  the envelope as plain settings. Report a safe error and leave it intact.
- The storage adapter must protect integrity as well as confidentiality. It may
  borrow the plaintext input while sealing it, but must not retain it. An adapter
  transfers ownership of the mutable plaintext it returns so the decoder can wipe
  those bytes. The in-memory JavaScript settings object remains visible to the
  authorized process; the codec is not a same-user/app isolation boundary.

## Compatibility expectations
Keep opt-in writes separate from compatible reads. Deploy read support to every
intended GUI and CLI consumer before requesting opt-in writes. Missing storage
support must not permit downgrading an encrypted file to plaintext. Code paths that
write settings must serialize writers and use atomic replacement so that any error
leaves the original intact. Do not migrate on read, drop unknown fields, or create
plaintext backup copies. Rollback to an older release requires an explicit supported
handoff; do not assume that older versions read this format.
