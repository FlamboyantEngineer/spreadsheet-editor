# Vendored anti-slop Oxlint plugin

Source: [dmmulroy/anti-slop](https://github.com/dmmulroy/anti-slop), commit
`63dbb09f73438e550a6991dc6d778f979ffbf183` (2026-11-20), copied from
`skills/install-anti-slop/assets/anti-slop/` by that commit's `scripts/install.mjs`. The copy is
byte-identical to the upstream `src/` without its tests.

- `LICENSE` is the upstream root MIT license, retained verbatim.
- `vendor/eslint-stylistic/` keeps its own license and `UPSTREAM.md`.
- Deviation: the Effect rules (`effect/`) were not copied; this repository does not depend on
  Effect.
- `@oxlint/plugins` is pinned to the resolved `oxlint` version (1.96.0); upgrade both together.

`oxlint.config.ts` enables only the rules the Cloudflare preset does not already carry as
`quality/*`; [docs/LINTING.md](../../../docs/LINTING.md) lists which plugin owns each rule. To pick up
upstream fixes, diff this directory against the new upstream assets from the commit above and port
the changes, keeping local edits.
