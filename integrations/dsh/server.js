import { accessSync, constants, existsSync, statSync } from 'node:fs'
import { homedir } from 'node:os'
import path from 'node:path'

const releases = 'https://github.com/recued/office-routines/releases'

// findServer works out how DSH starts OfficeRoutines on this computer: the
// ofrt command, and the Office companion's connection file when the companion
// has run, so the agent can also reach documents open in Office. ofrt finds
// OfficeCLI itself. The row's config can limit saved files to allowFolders,
// name the command, or replace the arguments entirely with args.
export function findServer({
  config = {},
  env = process.env,
  platform = process.platform,
  home = homedir(),
  files = localFiles,
} = {}) {
  const paths = platform === 'win32' ? path.win32 : path.posix
  const command = text(config.command) || findOfrt(env, platform, home, files, paths)
  if (!command) {
    throw new Error(
      `OfficeRoutines' ofrt command was not found. Install OfficeRoutines from ${releases}, then restart DSH, ` +
        "or set command in this plugin's configuration to the full path of ofrt.",
    )
  }
  if (Array.isArray(config.args) && config.args.every((arg) => typeof arg === 'string')) {
    if (config.allowFolders !== undefined && config.allowFolders !== null) {
      throw new Error('Set allowFolders or args, not both: args replaces every argument, so add --allow-folder to it.')
    }
    return { command, args: [...config.args] }
  }
  const args = ['job', 'mcp']
  const connection = findConnection(env, platform, home, files, paths)
  if (connection) {
    args.push('--excel', connection)
  }
  for (const folder of allowedFolders(config.allowFolders, home, files, paths)) {
    args.push('--allow-folder', folder)
  }
  return { command, args }
}

// allowedFolders reads allowFolders: one folder or a list, each absolute or
// starting with ~, and each an existing directory, as ofrt requires.
function allowedFolders(value, home, files, paths) {
  if (value === undefined || value === null) {
    return []
  }
  const folders = Array.isArray(value) ? value : [value]
  return folders.map((folder) => {
    if (typeof folder !== 'string' || folder.trim() === '') {
      throw new Error('allowFolders holds folder paths, such as ~/OfficeJobs.')
    }
    let full = folder
    if (folder === '~' || folder.startsWith('~/') || folder.startsWith('~\\')) {
      full = paths.join(home, folder.slice(1))
    }
    if (!paths.isAbsolute(full)) {
      throw new Error(`allowFolders needs a full path or one starting with ~, not ${JSON.stringify(folder)}.`)
    }
    if (!files.isDirectory(full)) {
      throw new Error(`allowFolders names ${JSON.stringify(folder)}, which is not an existing folder.`)
    }
    return full
  })
}

const localFiles = {
  exists: (file) => existsSync(file),
  isProgram(file) {
    try {
      if (!statSync(file).isFile()) {
        return false
      }
      accessSync(file, constants.X_OK)
      return true
    } catch {
      return false
    }
  },
  isFile(file) {
    try {
      return statSync(file).isFile()
    } catch {
      return false
    }
  },
  isDirectory(file) {
    try {
      return statSync(file).isDirectory()
    } catch {
      return false
    }
  },
}

function text(value) {
  return typeof value === 'string' && value.trim() !== '' ? value : ''
}

// findOfrt looks on PATH, then where each OfficeRoutines installer puts ofrt,
// since DSH started from a desktop app may not have the shell's PATH.
function findOfrt(env, platform, home, files, paths) {
  const program = platform === 'win32' ? 'ofrt.exe' : 'ofrt'
  const onPath = (env.PATH ?? env.Path ?? '')
    .split(platform === 'win32' ? ';' : ':')
    .filter((dir) => paths.isAbsolute(dir))
    .map((dir) => paths.join(dir, program))
  const installed = {
    darwin: [
      '/Applications/OfficeRoutines.app/Contents/MacOS/ofrt',
      paths.join(home, 'Applications', 'OfficeRoutines.app', 'Contents', 'MacOS', 'ofrt'),
      '/opt/homebrew/bin/ofrt',
      '/usr/local/bin/ofrt',
      paths.join(home, '.local', 'bin', 'ofrt'),
    ],
    linux: [paths.join(home, '.local', 'bin', 'ofrt')],
    win32: env.LOCALAPPDATA ? [paths.join(env.LOCALAPPDATA, 'Programs', 'OfficeRoutines', 'ofrt.exe')] : [],
  }[platform] ?? []
  return [...onPath, ...installed].find((file) => files.isProgram(file)) ?? ''
}

// findConnection finds the connection file the Office companion writes for
// its default port, the way ofrt job mcp install does.
function findConnection(env, platform, home, files, paths) {
  let file = ''
  if (platform === 'darwin') {
    const config = paths.join(home, 'Library', 'Application Support')
    const legacy = paths.join(config, 'OfficeRelay')
    const state = setting(env, 'MAC_STATE') || (files.exists(legacy) ? legacy : paths.join(config, 'OfficeRoutines'))
    file = paths.join(state, `connection-${setting(env, 'MAC_PORT') || '8765'}.json`)
  } else if (platform === 'win32' && env.LOCALAPPDATA) {
    const legacy = paths.join(env.LOCALAPPDATA, 'OfficeRelay', 'pilot')
    const state = files.exists(legacy) ? legacy : paths.join(env.LOCALAPPDATA, 'OfficeRoutines', 'pilot')
    file = paths.join(state, 'connection.json')
  }
  return file && files.isFile(file) ? file : ''
}

// setting reads an ofrt setting, or the OfficeRelay one it replaced.
function setting(env, name) {
  return Object.hasOwn(env, `OFRT_${name}`) ? env[`OFRT_${name}`] : (env[`OFFICERELAY_${name}`] ?? '')
}
