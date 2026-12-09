/**
 * python.js —— 自动定位可用 Python 解释器并安全执行工具脚本
 * 查找顺序：
 *   1. 显式传入的 pythonExe
 *   2. 环境变量 PPTX_PYTHON / DSH_PPTX_PYTHON
 *   3. 同级或上级便携运行时 runtime/python.exe（Windows 免安装版）
 *   4. 系统 PATH 中的 python3 / python
 */

import { spawn, spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = resolve(__dirname, '..');

let cachedExe = null;

function isUsablePython(exe) {
  try {
    const r = spawnSync(exe, ['-c', 'import pptx; print("ok")'], {
      timeout: 8000,
      windowsHide: true,
      encoding: 'utf-8',
      env: { ...process.env, PYTHONUTF8: '1' },
    });
    return r.status === 0 && (r.stdout || '').trim().endsWith('ok');
  } catch {
    return false;
  }
}

export function findPython(override) {
  if (override && existsSync(override)) return override;
  if (cachedExe && existsSync(cachedExe)) return cachedExe;

  const candidates = [];
  const envPy = process.env.PPTX_PYTHON || process.env.DSH_PPTX_PYTHON;
  if (envPy) candidates.push(envPy);

  // 便携运行时自动探测
  const portableWin = resolve(PROJECT_ROOT, 'runtime', 'python.exe');
  const portableWinUp = resolve(PROJECT_ROOT, '..', 'runtime', 'python.exe');
  const venvLinux = resolve(PROJECT_ROOT, '.venv', 'bin', 'python');
  const venvWin = resolve(PROJECT_ROOT, '.venv', 'Scripts', 'python.exe');
  for (const p of [portableWin, portableWinUp, venvLinux, venvWin]) {
    if (existsSync(p)) candidates.push(p);
  }

  candidates.push('python3', 'python');

  for (const c of candidates) {
    if (isUsablePython(c)) {
      cachedExe = c;
      return c;
    }
  }
  return candidates[0];
}

export function runScript({ pythonExe, toolsDir, script, args = [], timeoutMs = 45000 }) {
  const exe = findPython(pythonExe);
  const scriptPath = resolve(toolsDir, script);
  if (!existsSync(scriptPath)) {
    return Promise.resolve({
      code: 2,
      stdout: '',
      stderr: `找不到工具脚本: ${script}`,
      ok: false,
    });
  }

  return new Promise((res) => {
    const child = spawn(exe, ['-X', 'utf8', scriptPath, ...args], {
      windowsHide: true,
      env: {
        ...process.env,
        PYTHONUTF8: '1',
        PYTHONIOENCODING: 'utf-8',
      },
    });

    let stdout = '';
    let stderr = '';
    let settled = false;

    const timer = setTimeout(() => {
      if (settled) return;
      settled = true;
      try { child.kill('SIGKILL'); } catch {}
      res({
        code: 124,
        stdout,
        stderr: `执行超时（>${Math.round(timeoutMs / 1000)}s）`,
        ok: false,
      });
    }, timeoutMs);

    child.stdout.on('data', (d) => { stdout += d.toString('utf-8'); });
    child.stderr.on('data', (d) => { stderr += d.toString('utf-8'); });
    child.on('error', (err) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      res({ code: 127, stdout, stderr: err.message, ok: false });
    });
    child.on('close', (code) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      res({ code: code ?? 1, stdout, stderr, ok: code === 0 });
    });
  });
}

export function checkEnvironment({ pythonExe, toolsDir }) {
  const exe = findPython(pythonExe);
  const probe = spawnSync(
    exe,
    [
      '-c',
      'import sys, json; ' +
      'res={"python": sys.version.split()[0]}; ' +
      'exec("try:\\n import pptx\\n res[\'python_pptx\']=pptx.__version__\\nexcept Exception:\\n res[\'python_pptx\']=None"); ' +
      'exec("try:\\n import PIL\\n res[\'pillow\']=PIL.__version__\\nexcept Exception:\\n res[\'pillow\']=None"); ' +
      'print(json.dumps(res))',
    ],
    { timeout: 8000, windowsHide: true, encoding: 'utf-8' }
  );
  let info = { python: null, python_pptx: null, pillow: null };
  if (probe.status === 0 && probe.stdout) {
    try { info = JSON.parse(probe.stdout.trim()); } catch {}
  }
  const hasTools = existsSync(resolve(toolsDir, 'ppt_inspect.py')) && existsSync(resolve(toolsDir, 'ppt_qc.py'));
  return {
    ok: Boolean(info.python_pptx && hasTools),
    python_version: info.python,
    python_pptx: info.python_pptx,
    pillow: info.pillow,
    tools_ready: hasTools,
  };
}
