const fs = require('node:fs');
const path = require('node:path');
const { execFile } = require('node:child_process');
const { promisify } = require('node:util');

const execFileAsync = promisify(execFile);

// 必须异步：icacls/robocopy 用 spawnSync 会冻结主进程最长 45 秒，
// 期间窗口无响应、IPC 排队，MCP 与 CDP 探测都会超时。
async function statusCode(command, args) {
  try {
    await execFileAsync(command, args, { windowsHide: true, timeout: 15000 });
    return 0;
  } catch (error) {
    if (typeof error.code === 'number') return error.code;
    throw error;
  }
}

async function expect(command, args, allowed) {
  const status = await statusCode(command, args);
  if (!allowed.includes(status)) throw new Error(`${command} 执行失败（${status}）`);
  return status;
}

async function replaceFilePreservingSecurity(temporaryPath, destinationPath) {
  if (!path.isAbsolute(temporaryPath) || !path.isAbsolute(destinationPath)) throw new Error('替换文件必须使用绝对路径');
  const source = fs.realpathSync(temporaryPath);
  const target = fs.realpathSync(destinationPath);
  const targetDirectory = path.dirname(target);
  const fileName = path.basename(target);
  const staging = fs.mkdtempSync(path.join(targetDirectory, '.jianzuo-acl-'));
  const stagedSource = path.join(staging, fileName);
  const aclFile = path.join(staging, 'security.dat');
  try {
    fs.renameSync(source, stagedSource);
  } catch (error) {
    fs.rmSync(staging, { recursive: true, force: true });
    throw error;
  }
  try {
    await expect('icacls.exe', [target, '/save', aclFile], [0]);
    await expect('robocopy.exe', [staging, targetDirectory, fileName, '/COPY:DAT', '/IS', '/IT', '/NFL', '/NDL', '/NJH', '/NJS', '/R:1', '/W:1'], [0, 1, 2, 3]);
    // icacls 会按传入目录解析保存下来的相对路径；状态 2 只是嵌套路径的无害告警。
    await expect('icacls.exe', [targetDirectory, '/restore', aclFile, '/L', '/C'], [0, 2]);
    fs.rmSync(staging, { recursive: true, force: true });
  } catch (error) {
    try { fs.renameSync(stagedSource, target); } catch {}
    fs.rmSync(staging, { recursive: true, force: true });
    throw new Error(`${error.message}；文件内容已回滚到保存前状态`);
  }
}

module.exports = { replaceFilePreservingSecurity };
