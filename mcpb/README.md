# MCP Bundles and the MCP Registry

Each release carries MCP Bundles (`.mcpb`): one-click installs for Claude
Desktop and other apps that open them. A bundle starts `ofrt job mcp` with
saved files limited to one folder the user picks, and changes no documents open
in Office. MCPB names an operating system but not a processor, so the bundles
are Apple Silicon, x64 Windows (which Windows on Arm also runs), and x64 Linux.

`server.json` is the entry `com.recued/office-routines` in the official MCP
Registry (https://registry.modelcontextprotocol.io). It lists the bundles of one
release by address and SHA-256. GitHub's MCP registry, the VS Code MCP gallery,
and other directories read from it.

## Build the bundles for a release

On an Apple Silicon Mac, after the release's disk image and portable archives
are built, put them in one directory and run:

```sh
python3 scripts/build-mcpb.py 0.1.0-rc.20 <release files> <new output directory>
```

The macOS bundle reuses the signed `ofrt` from the disk image, and its tool
list comes from running it. Attach the three bundles to the GitHub release, and
regenerate the release's `SHA256SUMS` to cover them.

## Publish a new registry version

1. Point `server.json` at the new release: `version`, each `identifier`, and
   each `fileSha256` (from the build's `SHA256SUMS`). Keep `description` at 100
   characters or fewer.
2. Get `mcp-publisher` from
   https://github.com/modelcontextprotocol/registry/releases and check it
   against that release's checksums file. v1.8.21 published 0.1.0-rc.20.
3. `mcp-publisher validate mcpb/server.json`
4. `mcp-publisher login http --domain recued.com --private-key "$(cat ~/.config/recued-mcp-registry/com.recued.ed25519.hex)"`
   The `com.recued` names belong to the key that recued.com publishes at
   `/.well-known/mcp-registry-auth`.
5. `mcp-publisher publish mcpb/server.json`, then `mcp-publisher logout`.
6. Check: `curl -s "https://registry.modelcontextprotocol.io/v0.1/servers?search=com.recued/office-routines&version=latest"`

A published version cannot be deleted, only marked deprecated with
`mcp-publisher status`.
