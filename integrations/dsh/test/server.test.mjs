import assert from 'node:assert/strict'
import { test } from 'node:test'

import { findServer } from '../server.js'

// files describes a computer: programs, other files, and folders.
function files({ programs = [], other = [], folders = [] }) {
  return {
    isProgram: (file) => programs.includes(file),
    isFile: (file) => programs.includes(file) || other.includes(file),
    exists: (file) => programs.includes(file) || other.includes(file) || folders.includes(file),
    isDirectory: (file) => folders.includes(file),
  }
}

const mac = { platform: 'darwin', home: '/Users/owner' }
const support = '/Users/owner/Library/Application Support'

test('a Mac with ofrt on PATH and the companion running gets both', () => {
  const server = findServer({
    ...mac,
    env: { PATH: '/usr/bin:/opt/homebrew/bin' },
    files: files({ programs: ['/opt/homebrew/bin/ofrt'], other: [`${support}/OfficeRoutines/connection-8765.json`] }),
  })
  assert.deepEqual(server, {
    command: '/opt/homebrew/bin/ofrt',
    args: ['job', 'mcp', '--excel', `${support}/OfficeRoutines/connection-8765.json`],
  })
})

test('without the companion, the agent works with saved files', () => {
  const server = findServer({ ...mac, env: { PATH: '/opt/homebrew/bin' }, files: files({ programs: ['/opt/homebrew/bin/ofrt'] }) })
  assert.deepEqual(server.args, ['job', 'mcp'])
})

test('DSH started without the shell PATH still finds the Mac app', () => {
  const app = '/Applications/OfficeRoutines.app/Contents/MacOS/ofrt'
  const server = findServer({ ...mac, env: { PATH: '/usr/bin:/bin' }, files: files({ programs: [app] }) })
  assert.equal(server.command, app)
})

test("the companion's own settings and the OfficeRelay folder are followed", () => {
  const ofrt = '/usr/local/bin/ofrt'
  const legacy = `${support}/OfficeRelay`
  let server = findServer({
    ...mac,
    env: { PATH: '/usr/local/bin' },
    files: files({ programs: [ofrt], folders: [legacy], other: [`${legacy}/connection-8765.json`] }),
  })
  assert.deepEqual(server.args, ['job', 'mcp', '--excel', `${legacy}/connection-8765.json`])

  server = findServer({
    ...mac,
    env: { PATH: '/usr/local/bin', OFRT_MAC_STATE: '/srv/pilot', OFRT_MAC_PORT: '9000' },
    files: files({ programs: [ofrt], other: ['/srv/pilot/connection-9000.json'] }),
  })
  assert.deepEqual(server.args, ['job', 'mcp', '--excel', '/srv/pilot/connection-9000.json'])
})

test('Linux uses the per-user install', () => {
  const server = findServer({
    platform: 'linux',
    home: '/home/owner',
    env: { PATH: '/usr/bin' },
    files: files({ programs: ['/home/owner/.local/bin/ofrt'] }),
  })
  assert.deepEqual(server, { command: '/home/owner/.local/bin/ofrt', args: ['job', 'mcp'] })
})

test('Windows uses the PowerShell install and the pilot companion', () => {
  const local = 'C:\\Users\\owner\\AppData\\Local'
  const server = findServer({
    platform: 'win32',
    home: 'C:\\Users\\owner',
    env: { Path: 'C:\\Windows\\System32', LOCALAPPDATA: local },
    files: files({
      programs: [`${local}\\Programs\\OfficeRoutines\\ofrt.exe`],
      other: [`${local}\\OfficeRoutines\\pilot\\connection.json`],
    }),
  })
  assert.deepEqual(server, {
    command: `${local}\\Programs\\OfficeRoutines\\ofrt.exe`,
    args: ['job', 'mcp', '--excel', `${local}\\OfficeRoutines\\pilot\\connection.json`],
  })
})

test("the plugin's configuration chooses the command and arguments", () => {
  const server = findServer({
    ...mac,
    env: { PATH: '' },
    config: { command: '/opt/ofrt', args: ['job', 'mcp', '--allow-folder', '/Users/owner/Reports'] },
    files: files({}),
  })
  assert.deepEqual(server, { command: '/opt/ofrt', args: ['job', 'mcp', '--allow-folder', '/Users/owner/Reports'] })
})

test('without ofrt, activation fails and says where to get it', () => {
  assert.throws(
    () => findServer({ ...mac, env: { PATH: '/usr/bin' }, files: files({}) }),
    /ofrt command was not found\. Install OfficeRoutines from https:\/\/github\.com\/recued\/office-routines\/releases/,
  )
})

test('a relative PATH entry is not trusted', () => {
  assert.throws(() => findServer({ ...mac, env: { PATH: 'bin' }, files: files({ programs: ['bin/ofrt'] }) }), /not found/)
})

test('allowFolders limits saved files and keeps the companion', () => {
  const server = findServer({
    ...mac,
    env: { PATH: '/opt/homebrew/bin' },
    config: { allowFolders: ['~/OfficeJobs', '/Volumes/Share/Reports'] },
    files: files({
      programs: ['/opt/homebrew/bin/ofrt'],
      other: [`${support}/OfficeRoutines/connection-8765.json`],
      folders: ['/Users/owner/OfficeJobs', '/Volumes/Share/Reports'],
    }),
  })
  assert.deepEqual(server.args, [
    'job', 'mcp', '--excel', `${support}/OfficeRoutines/connection-8765.json`,
    '--allow-folder', '/Users/owner/OfficeJobs', '--allow-folder', '/Volumes/Share/Reports',
  ])
})

test('allowFolders may name one folder', () => {
  const server = findServer({
    ...mac,
    env: { PATH: '/opt/homebrew/bin' },
    config: { allowFolders: '~/OfficeJobs' },
    files: files({ programs: ['/opt/homebrew/bin/ofrt'], folders: ['/Users/owner/OfficeJobs'] }),
  })
  assert.deepEqual(server.args, ['job', 'mcp', '--allow-folder', '/Users/owner/OfficeJobs'])
})

test('allowFolders refuses what ofrt would refuse, saying why', () => {
  const computer = { ...mac, env: { PATH: '/opt/homebrew/bin' }, files: files({ programs: ['/opt/homebrew/bin/ofrt'] }) }
  assert.throws(() => findServer({ ...computer, config: { allowFolders: ['OfficeJobs'] } }), /needs a full path or one starting with ~, not "OfficeJobs"/)
  assert.throws(() => findServer({ ...computer, config: { allowFolders: ['~/Missing'] } }), /names "~\/Missing", which is not an existing folder/)
  assert.throws(() => findServer({ ...computer, config: { allowFolders: [7] } }), /holds folder paths/)
  assert.throws(
    () => findServer({ ...computer, config: { args: ['job', 'mcp'], allowFolders: ['~/OfficeJobs'] } }),
    /Set allowFolders or args, not both/,
  )
})
