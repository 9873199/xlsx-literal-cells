# Independent verification

Full local XlsxWriter suite: 1881 passed. Independent four checks: three passed, one failed. Failure is a non-finite numeric/output-contract edge case; no arbitrary formula execution demonstrated.

Use the exact argv/cwd in regression-r1 and contract-r1 (plus contract-r2 for the JSON-roundtrip confirmation). All code is imported from the unchanged frozen replay-source. Temporary data stays in cache. Dependency versions are pinned in requirements-lock.txt.
