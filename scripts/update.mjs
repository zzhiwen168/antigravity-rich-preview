#!/usr/bin/env node
import {
  checkForUpdates,
  performPluginUpdate,
  resolvePluginRoot,
} from "../sidecars/file_preview/lib/plugin-updater.mjs";

const checkOnly = process.argv.includes("--check");
const pluginRoot = resolvePluginRoot();

console.log(`Rich File Preview updater (target: ${pluginRoot})`);
const status = await checkForUpdates({ force: true, pluginRoot });

if (!status.ok && status.error) {
  console.error(`Check failed: ${status.error}`);
  process.exit(1);
}

console.log(`Installed: v${status.currentVersion}`);
console.log(`Latest:    v${status.latestVersion}`);

if (!status.updateAvailable) {
  console.log("Already up to date!");
  process.exit(0);
}

if (checkOnly) {
  console.log(`Update available: v${status.currentVersion} -> v${status.latestVersion}`);
  console.log(`Release: ${status.releaseUrl}`);
  process.exit(0);
}

console.log(`Updating v${status.currentVersion} -> v${status.latestVersion}...`);
const res = await performPluginUpdate({ isAuto: false, pluginRoot });
if (res.ok) {
  console.log(res.message);
  process.exit(0);
} else {
  console.error(`Update skipped/failed: ${res.message}`);
  process.exit(res.skipped ? 0 : 1);
}
