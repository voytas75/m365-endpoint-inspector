# Changelog

## Unreleased

- Added this changelog and documented how to record significant changes and releases in the [developer guide](README-DEV.md#released-baseline-and-regression-notes).

## [v1.1.0](https://github.com/voytas75/m365-endpoint-inspector/releases/tag/v1.1.0) - 2026-12-04

- Published a self-contained, unsigned Windows x64 MSI. Verify the download against the SHA-256 file attached to the release.
- The MSI version and payload were inspected without installing it. Clean Windows VM acceptance for installation, upgrade, and uninstallation was deferred; the MSI was not run on the build host.

## [v1.0.0](https://github.com/voytas75/m365-endpoint-inspector/releases/tag/v1.0.0) - 2026-11-26

- Published a portable Windows x64 ZIP with the .NET runtime included. Verify the ZIP against `SHA256SUMS.txt`.
- Browse Worldwide requirements, import JSON/CSV, and export CSV.
- Restore the workspace and use an existing Worldwide cache offline, or fetch Worldwide data on a clean start.
- Check DNS, TCP, and HTTPS reachability.
- Use More → Local data to inspect storage and copy diagnostics.
