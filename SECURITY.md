# Security

Report a security issue privately to support@recued.com. If the repository
offers private vulnerability reporting, you can also use **Security →
Report a vulnerability**. [GitHub reporting instructions](https://docs.github.com/en/code-security/security-advisories/working-with-repository-security-advisories/privately-reporting-a-security-vulnerability)

Include the result of `ofrt job version`, your operating system, the
affected connection or command, and the observed impact. Remove
credentials and document contents before attaching logs.

The Office pane companion listens on loopback. Remote MCP uses a separate
listener with its own bearer credential and allowed folders. See
[connection setup](docs/mcp.md) for the controls available to operators.
