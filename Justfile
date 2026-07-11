default:
    @just --list

verify:
    bun run verify
    npm_config_cache=.tmp/npm-cache npm pack --dry-run

test:
    bun test

stdio-verify:
    bun run build
    node scripts/stdio-smoke.mjs

build:
    bun run build
