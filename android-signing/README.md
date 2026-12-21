# Android signing key

`office-suite.jks` signs the Android APKs of all three apps (Docs, Sheets, Slides) so that each new build installs as an update over the previous one.

This is a personal, sideload-only key kept in this private repository for convenience. To move it out of the repo: add repository secrets `ANDROID_KEYSTORE_BASE64` (base64 of the .jks) and `ANDROID_KEYSTORE_PASSWORD`, then delete this file. The workflows prefer the secrets when they exist.

If the key is ever replaced, the apps must be uninstalled once before the new builds will install.
