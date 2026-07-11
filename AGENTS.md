# Numera MCP Agent Guide

This repository owns only the stdio Model Context Protocol adapter and its safe
filesystem boundary. Workbook semantics remain in exact-pinned Numera Core and
XLSX packages.

- Keep stdout protocol-only. Diagnostics belong on stderr.
- Keep all file access beneath the configured `--root`; reject traversal,
  absolute paths, NUL bytes, and symlink escapes.
- Mutation tools preserve inputs, require a fresh output path and expected
  SHA-256, validate the complete batch before writing, and commit atomically.
- Tool schemas expose intention-level workbook operations, never browser,
  Canvas, VectoJS Scene, or CLI subprocess concepts.
- Write documentation and code comments in English. Comments explain security
  invariants, ownership, and non-obvious tradeoffs.
- Use Bun, TypeScript 7, Oxlint, Prettier, Changesets, and the repository's
  verification scripts. Follow the workspace root `AGENTS.md` for workstreams,
  releases, governance, and documentation.
