# Changelog

Notable changes are recorded here. Entries under Unreleased are not yet part of a tagged release.

## [Unreleased]

### Fixed

- Recognize configured FQDN wildcards, including Default Acquire's `*` for concrete hostnames and wildcard queries such as `*.example.com`, in What-If acquisition analysis instead of showing a false "Traffic escape" warning. Preserve bypass precedence, including IP-based URL destinations with explicit ports, and keep acquisition separate from cloud filtering decisions. This remains configuration-based analysis, not verification of live traffic; port/protocol-aware evaluation is not included.
