# Frozen reference implementation (v1)

A byte-for-byte copy of `src/core` (tests removed) taken at commit `HEAD` before the
performance rewrite (row/column ids, formula templates, columnar storage, formula groups,
worker engine). **Never edit these files.** Differential tests run random command sequences
against both this copy and the live `src/core` and require identical formula text and values.
Delete this folder only after the rewrite has shipped and the differential suite has been
retired.
