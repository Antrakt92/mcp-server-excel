import { createRequire } from 'node:module';

import { foregroundChild } from 'foreground-child';

const require = createRequire(import.meta.url);

export function createLauncher({ packageName, commandName }) {
  function resolveRuntime({
    platform = process.platform,
    arch = process.arch,
    resolvePackage = name => require.resolve(name)
  } = {}) {
    if (platform !== 'win32') {
      throw new Error('ExcelMcp is Windows only.');
    }

    if (arch !== 'x64' && arch !== 'arm64') {
      throw new Error(`ExcelMcp requires Windows x64 or Arm64; this Node.js process is ${arch}.`);
    }

    const runtimePackageName = `${packageName}-win32-${arch}`;
    try {
      return resolvePackage(runtimePackageName);
    } catch (cause) {
      throw new Error(
        `Could not find ${runtimePackageName}. Reinstall ${packageName} ` +
          'with optional dependencies enabled; do not use --omit=optional.',
        { cause }
      );
    }
  }

  function launch({
    args = process.argv.slice(2),
    platform = process.platform,
    arch = process.arch,
    resolvePackage,
    foreground = foregroundChild,
    stderr = process.stderr
  } = {}) {
    const executable = resolveRuntime({ platform, arch, resolvePackage });
    const startupError = `Could not start ${packageName}. Check executable access or reinstall the package.`;
    let started = false;
    let startFailed = false;
    let child;
    try {
      child = foreground(executable, args, {
        shell: false,
        stdio: 'inherit',
        windowsHide: true
      }, () => startFailed ? 1 : undefined);
    } catch (cause) {
      throw new Error(startupError, { cause });
    }

    // A failed spawn emits error then close, possibly without exit. Leave real
    // child exits to foreground-child and never print the error's spawnargs.
    child.once('spawn', () => { started = true; });
    child.on('error', () => {
      if (started) {
        stderr.write(`${commandName}: Child process error after startup.\n`);
      } else if (!startFailed) {
        startFailed = true;
        stderr.write(`${commandName}: ${startupError}\n`);
      }
    });
    return child;
  }

  function main({ launchProcess = launch, stderr = process.stderr } = {}) {
    try {
      launchProcess({ stderr });
      return undefined;
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      stderr.write(`${commandName}: ${message}\n`);
      return 1;
    }
  }

  return { resolveRuntime, launch, main };
}
