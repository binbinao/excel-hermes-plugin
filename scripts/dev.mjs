#!/usr/bin/env node
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';

const ROOT = path.dirname(path.dirname(fileURLToPath(import.meta.url)));

const processes = [
  {
    name: 'shared',
    color: '\x1b[36m',
    cmd: 'pnpm',
    args: ['--filter', '@excel-hermes/shared', 'run', 'dev'],
  },
  {
    name: 'bridge',
    color: '\x1b[35m',
    cmd: 'pnpm',
    args: ['--filter', '@excel-hermes/bridge', 'run', 'dev'],
  },
  {
    name: 'addin',
    color: '\x1b[33m',
    cmd: 'pnpm',
    args: ['--filter', '@excel-hermes/addin', 'run', 'dev'],
  },
];

const RESET = '\x1b[0m';

function runOne({ name, color, cmd, args }) {
  const child = spawn(cmd, args, {
    cwd: ROOT,
    stdio: ['ignore', 'pipe', 'pipe'],
    env: process.env,
  });
  const prefix = `${color}[${name}]${RESET} `;
  const relay = (chunk) => {
    const lines = chunk.toString().split('\n');
    for (const line of lines) {
      if (line.length > 0) process.stdout.write(prefix + line + '\n');
    }
  };
  child.stdout.on('data', relay);
  child.stderr.on('data', relay);
  child.on('exit', (code, signal) => {
    process.stdout.write(`${prefix}exited (code=${code ?? 'null'}, signal=${signal ?? 'null'})\n`);
    shutdown();
  });
  return child;
}

const children = processes.map(runOne);

function shutdown() {
  for (const c of children) {
    if (!c.killed) c.kill('SIGTERM');
  }
  setTimeout(() => process.exit(0), 200);
}

process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);

process.stdout.write(
  `${'\x1b[32m'}[dev]${RESET} starting 3 watchers: shared (cyan), bridge (magenta), addin (yellow)\n`,
);
