# Neuprose host integration

This directory contains a modified copy of the MIT-licensed Nature Image2PPT
runtime. The original source repository and commit are recorded in
`manifest.yaml`; the upstream copyright notice and license remain in `LICENSE`.

The local patch adds the `neuprose-image` backend for the trusted
Neuprose `image_generate` host. The host records its actual provider and
model and the selected output hash during `image import`; the runtime binds
the copied output, source page and any processed split assets to their hashes
in page/deck validation and QA. The original producer contracts and their
fallback rules remain available. Host-supplied provider identity is a trust
boundary, not a cryptographic attestation.
