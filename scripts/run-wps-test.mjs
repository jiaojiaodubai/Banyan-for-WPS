#!/usr/bin/env node
/*
  Run the live WPS test suite through the debug bridge.

  Why this wrapper exists instead of calling `wps-bridge` directly:

  1. `--launch` can only start a fresh WPS when none is running (WPS is
     single-instance). A page-less leftover instance makes the bridge wait
     forever, so pre-existing WPS processes are refused with a clear message
     and only processes started by this run are closed afterwards.
  2. An installed end-user add-in (`Banyan_<version>` in publish.xml) triggers
     WPS's "加载项已被修改，是否继续加载？" modal after the plugin updates the
     bundle, and that modal blocks the dev add-in page. The dev test only needs
     the online dev add-in (`jspluginonline`), so the offline entry is hidden
     for the duration of the run and restored afterwards.
  3. `wps.exe` resolves a relative `--doc` against its own working directory;
     the fixture path is passed absolute.
  4. The bridge does not always own the WPS process it attached to (it may
     merge into an instance it considers "already running"), so the wrapper
     closes only the WPS processes that appeared during this run after the
     report line arrives, instead of waiting for the bridge to exit first.

  Usage: npm run test:wps
*/
import { execFileSync, spawn } from "node:child_process";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import process from "node:process";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const fixture = path.join(root, "test", "fixtures", "e2e.docx");
const bridgeCli = path.join(
  root,
  "node_modules",
  "wps-js-addin-debug-bridge",
  "bin",
  "cli.js",
);
const publishXmlPath = path.join(
  process.env.APPDATA ?? "",
  "kingsoft",
  "wps",
  "jsaddons",
  "publish.xml",
);
const REPORT_PATTERN = /tests=(\d+) passed=(\d+) failed=(\d+)/;

function listWpsPids() {
  try {
    const output = execFileSync(
      "powershell.exe",
      [
        "-NoProfile",
        "-NonInteractive",
        "-Command",
        "(Get-Process wps -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id) -join ','",
      ],
      { encoding: "utf8" },
    ).trim();
    return output ? output.split(",").map((value) => Number(value)) : [];
  } catch {
    return [];
  }
}

function killProcesses(pids) {
  for (const pid of pids) {
    try {
      execFileSync("taskkill.exe", ["/PID", String(pid), "/T", "/F"], {
        stdio: "ignore",
      });
    } catch {
      // The process may already be gone.
    }
  }
}

function listBridgeDevServerPids() {
  let port = 3889;
  try {
    const state = JSON.parse(
      readFileSync(path.join(root, ".wps-bridge.json"), "utf8"),
    );
    if (Number.isInteger(state.port) && state.port > 0) port = state.port;
  } catch {
    // No announcement file: fall back to the project dev port.
  }
  try {
    const output = execFileSync(
      "powershell.exe",
      [
        "-NoProfile",
        "-NonInteractive",
        "-Command",
        `(Get-NetTCPConnection -State Listen -LocalPort ${port} -ErrorAction SilentlyContinue | Select-Object -ExpandProperty OwningProcess) -join ','`,
      ],
      { encoding: "utf8" },
    ).trim();
    return output ? output.split(",").map((value) => Number(value)) : [];
  } catch {
    return [];
  }
}

function hideOfflineAddin() {
  if (!existsSync(publishXmlPath)) return null;
  const original = readFileSync(publishXmlPath, "utf8");
  const withoutOffline = original.replace(
    /<jsplugin\b[^>]*\bname="Banyan"[^>]*\/>\s*/g,
    "",
  );
  if (withoutOffline === original) return null;
  writeFileSync(publishXmlPath, withoutOffline, "utf8");
  return original;
}

function restorePublishXml(original) {
  if (original !== null) {
    writeFileSync(publishXmlPath, original, "utf8");
  }
}

function fail(message) {
  console.error(`[test:wps] ${message}`);
  process.exitCode = 1;
}

/**
 * Run the bridge and resolve with the report's failure count. The bridge can
 * stay alive after printing the report because it does not own every process
 * it attached to; as soon as the report is complete this function closes the
 * WPS processes created by this run, which lets the bridge exit.
 */
function runBridge(preExistingWps) {
  return new Promise((resolve) => {
    const child = spawn(
      process.execPath,
      [
        bridgeCli,
        "run",
        "./test/index.ts",
        "--expect-report",
        "--launch",
        "--doc",
        fixture,
      ],
      { cwd: root, stdio: ["ignore", "pipe", "pipe"] },
    );

    let report = null;
    let cleaningUp = false;
    let pending = "";

    const cleanupRunWps = () => {
      if (cleaningUp) return;
      cleaningUp = true;
      const started = listWpsPids().filter(
        (pid) => !preExistingWps.includes(pid),
      );
      if (started.length) {
        console.log(
          `[test:wps] Closing the WPS instance(s) started by this run: ${started.join(", ")}`,
        );
        killProcesses(started);
      }
      // The bridge exits once its host is gone; force it if it is still stuck.
      setTimeout(() => {
        if (!child.killed) child.kill();
      }, 10_000).unref();
    };

    const handleLine = (line) => {
      const match = REPORT_PATTERN.exec(line);
      if (match && !report) {
        report = {
          tests: Number(match[1]),
          passed: Number(match[2]),
          failed: Number(match[3]),
        };
        // Give the page a moment to flush the remaining report lines first.
        setTimeout(cleanupRunWps, 3_000).unref();
      }
    };

    child.stdout.on("data", (chunk) => {
      process.stdout.write(chunk);
      pending += chunk.toString("utf8");
      const lines = pending.split(/\r?\n/);
      pending = lines.pop() ?? "";
      for (const line of lines) handleLine(line);
    });
    child.stderr.on("data", (chunk) => {
      process.stderr.write(chunk);
    });
    child.on("error", (error) => {
      console.error(`[test:wps] Failed to start the bridge: ${error.message}`);
      resolve(null);
    });
    child.on("exit", (code) => {
      if (pending) handleLine(pending);
      if (report) {
        resolve(report.failed);
        return;
      }
      console.error(
        `[test:wps] The bridge exited (code ${code ?? "unknown"}) without a test report.`,
      );
      resolve(null);
    });
  });
}

async function main() {
  if (!existsSync(bridgeCli)) {
    fail(
      "wps-js-addin-debug-bridge is not installed (run npm install in integrations/Banyan-for-WPS).",
    );
    return;
  }
  if (!existsSync(fixture)) {
    fail(`Live-test fixture is missing: ${fixture}`);
    return;
  }

  const preExistingWps = listWpsPids();
  if (preExistingWps.length) {
    fail(
      `Detected an already running WPS instance (pid ${preExistingWps.join(", ")}). ` +
        "The bridge can only attach to a fresh instance: close WPS and rerun npm run test:wps.",
    );
    return;
  }

  const preExistingDevServers = listBridgeDevServerPids();
  const originalPublish = hideOfflineAddin();
  let failed = null;
  try {
    failed = await runBridge(preExistingWps);
  } finally {
    restorePublishXml(originalPublish);
    const leftover = listWpsPids().filter(
      (pid) => !preExistingWps.includes(pid),
    );
    if (leftover.length) killProcesses(leftover);
    const leftoverDevServers = listBridgeDevServerPids().filter(
      (pid) => !preExistingDevServers.includes(pid),
    );
    if (leftoverDevServers.length) killProcesses(leftoverDevServers);
  }

  if (failed === null) {
    process.exitCode = 1;
    return;
  }
  if (failed > 0) {
    console.error(`[test:wps] ${failed} test(s) failed.`);
    process.exitCode = 1;
    return;
  }
  console.log("[test:wps] Live WPS suite passed.");
}

main().catch((error) => {
  console.error(`[test:wps] ${error instanceof Error ? error.message : String(error)}`);
  process.exitCode = 1;
});
