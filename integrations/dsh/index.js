import { findServer } from './server.js'

export const name = 'officeroutines'
export const inject = ['mcpManager']

// apply registers OfficeRoutines with DSH's MCP server manager for as long as
// the plugin runs. Without ofrt, activation fails and says how to install it.
export function apply(ctx, config) {
  const server = findServer({ config: config ?? {} })
  ctx.mcpManager.register('officeroutines', { transport: 'stdio', command: server.command, args: server.args })
}
