#!/usr/bin/env node
/**
 * 配置或取消 Windows Doc Viewer 路由补丁自动运行：
 * 1. Windows 任务计划程序开机/登录静默自检（备用 HKCU Run 注册表项）
 * 2. 生成共享可组合启动器（%USERPROFILE%\.gemini\antigravity\launch-antigravity.vbs），
 *    与 antigravity-zh-patch 共享 patch-autostart.json 注册表与快捷方式接管，互不覆盖。
 */

import fs from 'fs';
import os from 'os';
import path from 'path';
import { execFileSync } from 'child_process';
import { fileURLToPath } from 'url';
import { resolveAntigravityPaths, resolveAntigravityExecutable } from './locate-antigravity.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const argv = process.argv.slice(2);
const action = (argv.find((a) => ['enable', 'disable', 'status'].includes(a)) || 'status').toLowerCase();
const noReplaceShortcut = argv.includes('--no-replace-shortcut');
const createDedicatedShortcut = argv.includes('--create-shortcut');
const dirArgs = [];
for (let i = 0; i < argv.length; i++) {
  const arg = argv[i];
  if (arg === '--dir' || arg === '-d') {
    if (i + 1 < argv.length) {
      dirArgs.push(arg, argv[++i]);
    }
  } else if (arg.startsWith('--dir=')) {
    dirArgs.push(arg);
  } else if (!['enable', 'disable', 'status', '--replace-shortcut', '--no-replace-shortcut', '--create-shortcut'].includes(arg)) {
    dirArgs.push(arg);
  }
}

if (process.platform !== 'win32') {
  console.error('[提示] setup-autostart.mjs 目前仅支持 Windows 自动启动配置。');
  process.exit(1);
}

const PATCH_ID = 'doc-viewer';
const PATCH_DISPLAY_NAME = 'Doc Viewer 文档路由';
const TASK_NAME = 'AntigravityDocViewerAutoPatch';
const REG_RUN_KEY = 'HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run';
const REG_LENOVO_DISABLED = 'HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Run\\LenovoDisabled';
const REG_VALUE_NAME = 'AntigravityDocViewerAutoPatch';

const testRoot = (process.env.AGY_AUTOSTART_TEST_ROOT || '').trim();
const isTestMode = Boolean(testRoot);

const startupVbs = isTestMode
  ? path.join(testRoot, PATCH_ID, 'startup-check.vbs')
  : path.join(__dirname, 'startup-check.vbs');
const legacyLocalLaunchVbs = isTestMode
  ? path.join(testRoot, PATCH_ID, 'launch-doc-viewer.vbs')
  : path.join(__dirname, 'launch-doc-viewer.vbs');
const sharedDir = isTestMode
  ? path.join(testRoot, 'shared')
  : path.join(os.homedir(), '.gemini', 'antigravity');
const registryPath = path.join(sharedDir, 'patch-autostart.json');
const sharedLaunchVbs = path.join(sharedDir, 'launch-antigravity.vbs');
const mockOsStatePath = isTestMode ? path.join(testRoot, 'mock-os.json') : '';
const wscriptExe = path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'wscript.exe');

function runPowerShell(psScript, options = {}) {
  const fullScript =
    "$ProgressPreference = 'SilentlyContinue'\n[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\n" + psScript;
  const encoded = Buffer.from(fullScript, 'utf16le').toString('base64');
  return execFileSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', encoded], options);
}

function writeVbsUtf16Le(filePath, content) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const normalized = content.replace(/\r?\n/g, '\r\n');
  const bom = Buffer.from([0xff, 0xfe]);
  const body = Buffer.from(normalized, 'utf16le');
  fs.writeFileSync(filePath, Buffer.concat([bom, body]));
}

function readTextAutoEncoding(filePath) {
  const buf = fs.readFileSync(filePath);
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return buf.subarray(2).toString('utf16le');
  }
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    const swapped = Buffer.alloc(buf.length - 2);
    for (let i = 2; i + 1 < buf.length; i += 2) {
      swapped[i - 2] = buf[i + 1];
      swapped[i - 1] = buf[i];
    }
    return swapped.toString('utf16le');
  }
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return buf.subarray(3).toString('utf8');
  }
  return buf.toString('utf8');
}

function getSpecialFolder(name) {
  if (isTestMode) return '';
  try {
    return runPowerShell(`[Environment]::GetFolderPath('${name}')`, { encoding: 'utf8' }).trim();
  } catch {
    return '';
  }
}

const appDataDir = process.env.APPDATA || path.join(process.env.USERPROFILE || os.homedir(), 'AppData', 'Roaming');
const desktopDir = isTestMode
  ? path.join(testRoot, 'desktop')
  : (getSpecialFolder('Desktop') || path.join(process.env.USERPROFILE || os.homedir(), 'Desktop'));
const startMenuProgramsDir = isTestMode
  ? path.join(testRoot, 'startMenu')
  : (getSpecialFolder('Programs') || path.join(appDataDir, 'Microsoft', 'Windows', 'Start Menu', 'Programs'));
const taskBarDir = isTestMode
  ? path.join(testRoot, 'taskBar')
  : path.join(appDataDir, 'Microsoft', 'Internet Explorer', 'Quick Launch', 'User Pinned', 'TaskBar');

const desktopDedicatedLnk = path.join(desktopDir, 'Antigravity (Doc Viewer).lnk');
const startMenuDedicatedLnk = path.join(startMenuProgramsDir, 'Antigravity (Doc Viewer).lnk');

const managedShortcuts = [
  {
    name: '桌面',
    lnk: path.join(desktopDir, 'Antigravity.lnk'),
    bak: path.join(desktopDir, 'Antigravity.orig.bak.lnk'),
    legacyBak: path.join(desktopDir, 'Antigravity.orig.lnk.bak'),
  },
  {
    name: '开始菜单',
    lnk: path.join(startMenuProgramsDir, 'Antigravity.lnk'),
    bak: path.join(startMenuProgramsDir, 'Antigravity.orig.bak.lnk'),
  },
  {
    name: '任务栏固定项',
    lnk: path.join(taskBarDir, 'Antigravity.lnk'),
    bak: path.join(taskBarDir, 'Antigravity.orig.bak.lnk'),
  },
];

function readMockOsState() {
  if (!isTestMode) return { tasks: {}, regRun: {} };
  try {
    const parsed = JSON.parse(fs.readFileSync(mockOsStatePath, 'utf8'));
    return {
      tasks: parsed?.tasks && typeof parsed.tasks === 'object' ? parsed.tasks : {},
      regRun: parsed?.regRun && typeof parsed.regRun === 'object' ? parsed.regRun : {},
    };
  } catch {
    return { tasks: {}, regRun: {} };
  }
}

function writeMockOsState(state) {
  if (!isTestMode) return;
  fs.mkdirSync(path.dirname(mockOsStatePath), { recursive: true });
  fs.writeFileSync(mockOsStatePath, JSON.stringify(state, null, 2), 'utf8');
}

function readShortcutInfo(lnkPath) {
  if (!fs.existsSync(lnkPath)) return null;
  if (isTestMode) {
    try {
      const parsed = JSON.parse(fs.readFileSync(lnkPath, 'utf8'));
      return {
        targetPath: String(parsed?.targetPath || ''),
        args: String(parsed?.args || ''),
      };
    } catch {
      return null;
    }
  }
  try {
    const ps = `
$ws = New-Object -ComObject WScript.Shell
$sc = $ws.CreateShortcut('${lnkPath.replace(/'/g, "''")}')
Write-Output ($sc.TargetPath + [char]9 + $sc.Arguments)
`;
    const out = runPowerShell(ps, {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
    const [targetPath = '', args = ''] = out.split('\t');
    return { targetPath, args };
  } catch {
    return null;
  }
}

function createShortcut(lnkPath, targetPath, args, iconPath, workingDir, description) {
  fs.mkdirSync(path.dirname(lnkPath), { recursive: true });
  if (isTestMode) {
    fs.writeFileSync(
      lnkPath,
      JSON.stringify({ targetPath, args, iconPath, workingDir, description }, null, 2),
      'utf8',
    );
    return;
  }
  const psScript = `
$ws = New-Object -ComObject WScript.Shell
$sc = $ws.CreateShortcut('${lnkPath.replace(/'/g, "''")}')
$sc.TargetPath = '${targetPath.replace(/'/g, "''")}'
$sc.Arguments = '${args.replace(/'/g, "''")}'
$sc.WorkingDirectory = '${workingDir.replace(/'/g, "''")}'
$sc.Description = '${description.replace(/'/g, "''")}'
if ('${iconPath.replace(/'/g, "''")}' -ne '') { $sc.IconLocation = '${iconPath.replace(/'/g, "''")},0' }
$sc.Save()
`;
  runPowerShell(psScript, { stdio: 'inherit' });
}

function queryScheduledTask() {
  if (isTestMode) {
    return Boolean(readMockOsState().tasks[TASK_NAME]);
  }
  try {
    runPowerShell(`Get-ScheduledTask -TaskName '${TASK_NAME}' -ErrorAction Stop | Out-Null`, { stdio: 'ignore' });
    return true;
  } catch {
    return false;
  }
}

function registerScheduledTask(vbsPath) {
  if (isTestMode) {
    const state = readMockOsState();
    state.tasks[TASK_NAME] = { execute: wscriptExe, args: `"${vbsPath}"` };
    writeMockOsState(state);
    return;
  }
  const ps = `
$action = New-ScheduledTaskAction -Execute '${wscriptExe.replace(/'/g, "''")}' -Argument '"${vbsPath.replace(/'/g, "''")}"'
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable
Register-ScheduledTask -TaskName '${TASK_NAME}' -Action $action -Trigger $trigger -Settings $settings -Description 'Antigravity Doc Viewer 路由开机自动检查' -Force | Out-Null
`;
  runPowerShell(ps, { stdio: ['ignore', 'pipe', 'pipe'] });
}

function unregisterScheduledTask() {
  if (isTestMode) {
    const state = readMockOsState();
    delete state.tasks[TASK_NAME];
    writeMockOsState(state);
    return;
  }
  try {
    runPowerShell(`Unregister-ScheduledTask -TaskName '${TASK_NAME}' -Confirm:$false -ErrorAction SilentlyContinue`, {
      stdio: 'ignore',
    });
  } catch {}
}

function readRunRegistryValue(key = REG_RUN_KEY) {
  if (isTestMode) {
    return readMockOsState().regRun[REG_VALUE_NAME] || '';
  }
  try {
    return execFileSync('reg.exe', ['query', key, '/v', REG_VALUE_NAME], {
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'ignore'],
    }).trim();
  } catch {
    return '';
  }
}

function writeRunRegistryValue(cmdValue) {
  if (isTestMode) {
    const state = readMockOsState();
    state.regRun[REG_VALUE_NAME] = cmdValue;
    writeMockOsState(state);
    return;
  }
  execFileSync('reg.exe', ['add', REG_RUN_KEY, '/v', REG_VALUE_NAME, '/t', 'REG_SZ', '/d', cmdValue, '/f'], {
    stdio: 'inherit',
  });
}

function deleteRunRegistryValues() {
  if (isTestMode) {
    const state = readMockOsState();
    delete state.regRun[REG_VALUE_NAME];
    writeMockOsState(state);
    return;
  }
  for (const key of [REG_RUN_KEY, REG_LENOVO_DISABLED]) {
    try {
      execFileSync('reg.exe', ['delete', key, '/v', REG_VALUE_NAME, '/f'], { stdio: 'ignore' });
    } catch {}
  }
}

function isWrappedShortcut(lnkPath) {
  const info = readShortcutInfo(lnkPath);
  return Boolean(info && info.args && /launch-(?:antigravity|doc-viewer)\.vbs/i.test(info.args));
}

function loadRegistry() {
  try {
    const raw = fs.readFileSync(registryPath, 'utf8');
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object') {
      return {
        version: 1,
        installDir: typeof parsed.installDir === 'string' ? parsed.installDir : '',
        antigravityExe: typeof parsed.antigravityExe === 'string' ? parsed.antigravityExe : '',
        baseArgs: typeof parsed.baseArgs === 'string' ? parsed.baseArgs : '',
        patches: parsed.patches && typeof parsed.patches === 'object' ? { ...parsed.patches } : {},
      };
    }
  } catch {}
  return { version: 1, installDir: '', antigravityExe: '', baseArgs: '', patches: {} };
}

function saveRegistry(registry) {
  fs.mkdirSync(sharedDir, { recursive: true });
  fs.writeFileSync(registryPath, JSON.stringify(registry, null, 2), 'utf8');
}

function extractVbsPathFromArgs(args) {
  if (!args) return '';
  const m = args.match(/"([^"]*?launch-(?:antigravity|doc-viewer)\.vbs)"/i) || args.match(/(\S*launch-(?:antigravity|doc-viewer)\.vbs)/i);
  return m ? m[1] : '';
}

function unescapeVbsStr(str) {
  return String(str || '').replace(/""/g, '"');
}

function escapeVbsStr(str) {
  return String(str || '').replace(/"/g, '""');
}

function parseLegacyVbsInfo(vbsPath) {
  if (!vbsPath || !fs.existsSync(vbsPath)) return null;
  try {
    const text = readTextAutoEncoding(vbsPath);
    const baseArgsMatch = text.match(/^\s*baseArgs\s*=\s*"((?:[^"]|"")*)"/m);
    const appExeMatch = text.match(/^\s*appExe\s*=\s*"([^"]+)"/m);
    const nodeExeMatch = text.match(/^\s*nodeExe\s*=\s*"([^"]+)"/m);
    const applyJsMatch = text.match(/^\s*applyJs\s*=\s*"([^"]+)"/m);
    const dirFlagMatch = text.match(/checkCmd\s*=\s*""""\s*&\s*nodeExe\s*&\s*"""\s*"""\s*&\s*applyJs\s*&\s*"""((?:[^"]|"")*)\s+--check-only"/i);
    const ensureMatches = [];
    const ensureRe = /^\s*EnsurePatch\s+"([^"]+)"\s*,\s*"([^"]+)"\s*,\s*"((?:[^"]|"")*)"/gm;
    let em;
    while ((em = ensureRe.exec(text)) !== null) {
      ensureMatches.push({
        nodeExe: em[1],
        applyScript: em[2],
        dirFlag: unescapeVbsStr(em[3]),
      });
    }
    return {
      baseArgs: baseArgsMatch ? unescapeVbsStr(baseArgsMatch[1]).trim() : '',
      appExe: appExeMatch ? appExeMatch[1] : '',
      nodeExe: nodeExeMatch ? nodeExeMatch[1] : '',
      applyScript: applyJsMatch ? applyJsMatch[1] : '',
      dirFlag: dirFlagMatch ? unescapeVbsStr(dirFlagMatch[1]) : '',
      ensurePatches: ensureMatches,
    };
  } catch {
    return null;
  }
}

function inferPatchEntry(applyScript, nodeExe, dirFlag, fallbackInstallDir) {
  const baseName = path.basename(applyScript).toLowerCase();
  if (baseName === 'apply-antigravity-zh.mjs') {
    return {
      id: 'zh-patch',
      name: '简体中文汉化',
      applyScript,
      nodeExe,
      installDir: fallbackInstallDir,
      dirFlag: dirFlag || '',
    };
  }
  if (baseName === 'apply-doc-viewer-router.mjs') {
    return {
      id: 'doc-viewer',
      name: PATCH_DISPLAY_NAME,
      applyScript,
      nodeExe,
      installDir: fallbackInstallDir,
      dirFlag: dirFlag || '',
    };
  }
  return null;
}

function importLegacyLauncherIfNeeded(registry, fallbackInstallDir) {
  let discoveredBaseArgs = '';
  const candidateVbsPaths = new Set();
  for (const item of managedShortcuts) {
    const info = readShortcutInfo(item.lnk);
    const vbsPath = extractVbsPathFromArgs(info?.args);
    if (vbsPath && path.resolve(vbsPath).toLowerCase() !== path.resolve(sharedLaunchVbs).toLowerCase()) {
      candidateVbsPaths.add(vbsPath);
    }
  }
  for (const vbsPath of candidateVbsPaths) {
    const parsed = parseLegacyVbsInfo(vbsPath);
    if (!parsed) continue;
    if (!discoveredBaseArgs && parsed.baseArgs) {
      discoveredBaseArgs = parsed.baseArgs;
    }
    const installFromApp = parsed.appExe ? path.dirname(parsed.appExe) : fallbackInstallDir;
    if (parsed.applyScript && fs.existsSync(parsed.applyScript)) {
      const entry = inferPatchEntry(parsed.applyScript, parsed.nodeExe || process.execPath, parsed.dirFlag, installFromApp);
      if (entry && !registry.patches[entry.id]) {
        registry.patches[entry.id] = entry;
      }
    }
    for (const ep of parsed.ensurePatches) {
      if (ep.applyScript && fs.existsSync(ep.applyScript)) {
        const entry = inferPatchEntry(ep.applyScript, ep.nodeExe || process.execPath, ep.dirFlag, installFromApp);
        if (entry && !registry.patches[entry.id]) {
          registry.patches[entry.id] = entry;
        }
      }
    }
  }
  return discoveredBaseArgs;
}

function collectPreservedArgsAndBackup(legacyBaseArgs, registryBaseArgs) {
  let preservedArgs = '';
  for (const item of managedShortcuts) {
    if (item.legacyBak && fs.existsSync(item.legacyBak) && !fs.existsSync(item.bak)) {
      try { fs.renameSync(item.legacyBak, item.bak); } catch {}
    }
    const curInfo = readShortcutInfo(item.lnk);
    if (curInfo && curInfo.targetPath && curInfo.targetPath.toLowerCase().endsWith('antigravity.exe')) {
      if (!preservedArgs && curInfo.args) preservedArgs = curInfo.args.trim();
      if (!fs.existsSync(item.bak)) {
        try { fs.copyFileSync(item.lnk, item.bak); } catch {}
      }
    } else if (!preservedArgs && fs.existsSync(item.bak)) {
      const bakInfo = readShortcutInfo(item.bak);
      if (bakInfo && bakInfo.args) preservedArgs = bakInfo.args.trim();
    }
  }
  if (!preservedArgs && legacyBaseArgs) preservedArgs = legacyBaseArgs.trim();
  if (!preservedArgs && registryBaseArgs) preservedArgs = registryBaseArgs.trim();
  return preservedArgs;
}

function getOrderedPatchList(registry) {
  const priority = ['zh-patch', 'doc-viewer'];
  const entries = Object.values(registry.patches || {}).filter(
    (p) => p && typeof p.applyScript === 'string' && p.applyScript.trim(),
  );
  entries.sort((a, b) => {
    const ia = priority.indexOf(a.id);
    const ib = priority.indexOf(b.id);
    if (ia !== -1 && ib !== -1) return ia - ib;
    if (ia !== -1) return -1;
    if (ib !== -1) return 1;
    return String(a.id).localeCompare(String(b.id));
  });
  return entries;
}

function buildUnifiedLauncherVbs(registry, antigravityExe, preservedArgs) {
  const orderedPatches = getOrderedPatchList(registry);
  const baseArgsVbs = preservedArgs ? ` ${escapeVbsStr(preservedArgs.trim())}` : '';
  const patchLines = orderedPatches.map(
    (p) => `EnsurePatch "${p.nodeExe || process.execPath}", "${p.applyScript}", "${escapeVbsStr(p.dirFlag || '')}"`,
  );

  return `Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
appExe = "${antigravityExe}"
baseArgs = "${baseArgsVbs}"

Sub EnsurePatch(nodeExe, applyJs, dirFlag)
  If Not fso.FileExists(applyJs) Then Exit Sub
  Dim checkCmd, patchCmd, rc
  checkCmd = """" & nodeExe & """ """ & applyJs & """" & dirFlag & " --check-only"
  rc = shell.Run(checkCmd, 0, True)
  If rc <> 0 Then
    patchCmd = """" & nodeExe & """ """ & applyJs & """" & dirFlag & " --if-needed --kill"
    shell.Run patchCmd, 7, True
  End If
End Sub

${patchLines.join('\n')}

extraArgs = ""
For Each a In WScript.Arguments
  extraArgs = extraArgs & " """ & a & """"
Next

shell.Run """" & appExe & """" & baseArgs & extraArgs, 1, False
`;
}

function syncLegacyZhLaunchers(registry, launcherContent) {
  const zhPatch = registry.patches?.['zh-patch'];
  if (!zhPatch?.applyScript) return;
  const legacyZhLaunch = isTestMode
    ? path.join(testRoot, 'zh-patch', 'launch-antigravity.vbs')
    : path.join(path.dirname(zhPatch.applyScript), 'launch-antigravity.vbs');
  if (fs.existsSync(legacyZhLaunch)) {
    writeVbsUtf16Le(legacyZhLaunch, launcherContent);
  }
}

if (action === 'status') {
  const taskExists = queryScheduledTask();
  const regVal = readRunRegistryValue();
  const registry = loadRegistry();
  const ordered = getOrderedPatchList(registry);
  console.log('=== Antigravity Doc Viewer 自动运行状态 ===');
  console.log('- Windows 任务计划程序 (开机/登录自检):', taskExists ? `已启用 (${TASK_NAME})` : '未启用');
  console.log('- 备用 Run 注册表项:', regVal ? `已启用 (${REG_RUN_KEY}\\${REG_VALUE_NAME})` : '未启用');
  console.log('- 开机检查脚本:', fs.existsSync(startupVbs) ? startupVbs : '未生成');
  console.log('- 共享自动运行配置:', fs.existsSync(registryPath) ? registryPath : '未生成');
  console.log('- 共享配置已激活补丁:', ordered.length ? ordered.map((p) => `${p.id}(${p.name})`).join(', ') : '无');
  console.log('- 统一启动器脚本:', fs.existsSync(sharedLaunchVbs) ? sharedLaunchVbs : '未生成');
  for (const item of managedShortcuts) {
    if (fs.existsSync(item.lnk)) {
      console.log(`- ${item.name}原「Antigravity」快捷方式已接管:`, isWrappedShortcut(item.lnk) ? '是' : '否');
    }
  }
  process.exit(0);
}

if (action === 'disable') {
  unregisterScheduledTask();
  console.log(`✓ 已移除 Windows 任务计划: ${TASK_NAME}`);
  deleteRunRegistryValues();

  for (const p of [startupVbs, legacyLocalLaunchVbs, desktopDedicatedLnk, startMenuDedicatedLnk]) {
    if (fs.existsSync(p)) {
      try {
        fs.unlinkSync(p);
        console.log('✓ 已移除:', p);
      } catch {}
    }
  }

  const registry = loadRegistry();
  delete registry.patches[PATCH_ID];
  const remaining = getOrderedPatchList(registry);

  if (remaining.length > 0) {
    saveRegistry(registry);
    const appExe = registry.antigravityExe || resolveAntigravityExecutable(registry.installDir || remaining[0].installDir || '');
    if (appExe) {
      const launcherContent = buildUnifiedLauncherVbs(registry, appExe, registry.baseArgs || '');
      writeVbsUtf16Le(sharedLaunchVbs, launcherContent);
      syncLegacyZhLaunchers(registry, launcherContent);
    }
    if (!noReplaceShortcut) {
      for (const item of managedShortcuts) {
        if (!fs.existsSync(item.lnk) || !isWrappedShortcut(item.lnk)) continue;
        try {
          createShortcut(
            item.lnk,
            wscriptExe,
            `"${sharedLaunchVbs}"`,
            appExe || '',
            sharedDir,
            'Antigravity（启动前自动检查已启用的补丁）',
          );
        } catch {}
      }
    }
    console.log(`✓ 已保留其他已启用补丁的自动运行: ${remaining.map((p) => p.id).join(', ')}`);
  } else {
    for (const p of [registryPath, sharedLaunchVbs]) {
      if (fs.existsSync(p)) {
        try { fs.unlinkSync(p); } catch {}
      }
    }
    for (const item of managedShortcuts) {
      const bakToUse = fs.existsSync(item.bak)
        ? item.bak
        : (item.legacyBak && fs.existsSync(item.legacyBak) ? item.legacyBak : '');
      if (bakToUse) {
        try {
          fs.copyFileSync(bakToUse, item.lnk);
          fs.unlinkSync(bakToUse);
          if (item.legacyBak && fs.existsSync(item.legacyBak)) fs.unlinkSync(item.legacyBak);
          console.log(`✓ 已还原${item.name}原版 Antigravity 快捷方式`);
        } catch {}
      }
    }
  }

  console.log('[完成] 已关闭 Doc Viewer 自动运行。');
  process.exit(0);
}

// enable
const { installDir } = resolveAntigravityPaths(dirArgs);
const antigravityExe = resolveAntigravityExecutable(installDir);
if (!antigravityExe) {
  console.error('[错误] 未找到 Antigravity.exe: ' + installDir);
  process.exit(1);
}

const nodeExe = process.execPath;
const applyScript = path.join(__dirname, 'apply-doc-viewer-router.mjs');
const dirFlag = dirArgs.length > 0 ? ` --dir "${installDir}"` : '';
const dirFlagVbs = escapeVbsStr(dirFlag);

const registry = loadRegistry();
const legacyBaseArgs = importLegacyLauncherIfNeeded(registry, installDir);
const preservedArgs = collectPreservedArgsAndBackup(legacyBaseArgs, registry.baseArgs);

registry.installDir = installDir;
registry.antigravityExe = antigravityExe;
registry.baseArgs = preservedArgs;
registry.patches[PATCH_ID] = {
  id: PATCH_ID,
  name: PATCH_DISPLAY_NAME,
  applyScript,
  nodeExe,
  installDir,
  dirFlag,
};
saveRegistry(registry);

// 1. 生成开机登录静默自检脚本，优先通过 Windows 任务计划程序注册
const startupContent = `Set shell = CreateObject("WScript.Shell")
cmd = """${nodeExe}"" ""${applyScript}""${dirFlagVbs} --if-needed --quiet --kill"
shell.Run cmd, 0, False
`;
writeVbsUtf16Le(startupVbs, startupContent);

deleteRunRegistryValues();
try {
  registerScheduledTask(startupVbs);
  console.log(`✓ 已启用 Windows 任务计划开机自检 (${TASK_NAME})`);
} catch {
  const runCmdValue = `"${wscriptExe}" "${startupVbs}"`;
  writeRunRegistryValue(runCmdValue);
  console.log(`✓ 已启用 Windows Run 注册表开机自检 (${REG_RUN_KEY}\\${REG_VALUE_NAME})`);
}

// 2. 生成共享可组合启动器（按顺序检查所有已注册补丁后拉起 Antigravity.exe）
const launcherContent = buildUnifiedLauncherVbs(registry, antigravityExe, preservedArgs);
writeVbsUtf16Le(sharedLaunchVbs, launcherContent);
syncLegacyZhLaunchers(registry, launcherContent);
console.log('✓ 已生成统一补丁启动脚本:', sharedLaunchVbs);

// 3. 接管桌面/开始菜单/任务栏原有 Antigravity 快捷方式（如不存在任何快捷方式或显式指定时创建专用图标）
let wrappedCount = 0;
if (!noReplaceShortcut) {
  for (const item of managedShortcuts) {
    if (!fs.existsSync(item.lnk)) continue;
    try {
      createShortcut(
        item.lnk,
        wscriptExe,
        `"${sharedLaunchVbs}"`,
        antigravityExe,
        sharedDir,
        'Antigravity（启动前自动检查汉化与 Doc Viewer 路由）',
      );
      wrappedCount += 1;
      console.log(`✓ 已接管${item.name}原 Antigravity 快捷方式`);
    } catch (e) {
      console.warn(`[提示] 未能接管${item.name}快捷方式:`, e.message);
    }
  }
}

if (createDedicatedShortcut || noReplaceShortcut || wrappedCount === 0) {
  try {
    createShortcut(
      desktopDedicatedLnk,
      wscriptExe,
      `"${sharedLaunchVbs}"`,
      antigravityExe,
      sharedDir,
      '启动 Antigravity（启动前自动检查并应用 Doc Viewer 文档路由）',
    );
    console.log('✓ 已创建桌面快捷方式:', desktopDedicatedLnk);
  } catch (e) {
    console.warn('[提示] 未能写入桌面快捷方式:', e.message);
  }
  if (fs.existsSync(startMenuProgramsDir)) {
    try {
      createShortcut(
        startMenuDedicatedLnk,
        wscriptExe,
        `"${sharedLaunchVbs}"`,
        antigravityExe,
        sharedDir,
        '启动 Antigravity（启动前自动检查并应用 Doc Viewer 文档路由）',
      );
      console.log('✓ 已创建开始菜单快捷方式:', startMenuDedicatedLnk);
    } catch {}
  }
}

const activeIds = getOrderedPatchList(registry).map((p) => p.id).join(' + ');
console.log('\n[完成] Doc Viewer 自动运行已配置：');
console.log(`  1. 每次开机登录会通过 Windows 任务计划 (${TASK_NAME}) 静默核对 app.asar，若因官方更新失效则自动重新注入；`);
console.log(`  2. 通过桌面/开始菜单/任务栏中的 Antigravity 图标启动时，将按顺序毫秒级校验 [${activeIds}] 后直接启动客户端。`);
