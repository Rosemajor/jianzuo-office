import fs from 'node:fs/promises';
import path from 'node:path';
import JSZip from 'jszip';

const root = path.resolve(import.meta.dirname, '..');
const source = path.join(root, 'jianzuo-qoder-plugin');
const output = process.argv[2] ? path.resolve(process.argv[2]) : path.join(root, 'release', 'jianzuo-office-qoder-plugin.zip');
const manifest = JSON.parse(await fs.readFile(path.join(source, '.qoder-plugin', 'plugin.json'), 'utf8'));
const mcp = JSON.parse(await fs.readFile(path.join(source, '.mcp.json'), 'utf8'));
const skill = await fs.readFile(path.join(source, 'skills', 'jianzuo-office', 'SKILL.md'), 'utf8');

if (manifest.name !== 'jianzuo-office') throw new Error('插件名称不匹配');
if (!manifest.displayName || !manifest.version || !manifest.description) throw new Error('插件清单缺少必要字段');
if (!mcp.mcpServers?.['jianzuo-office']?.url?.startsWith('http://127.0.0.1:')) throw new Error('MCP 配置必须使用本机回环地址');
if (!/^---\nname: jianzuo-office\ndescription: .+\n---\n/.test(skill)) throw new Error('Skill frontmatter 无效');

const zip = new JSZip();
async function addDirectory(directory, prefix = '') {
  for (const entry of await fs.readdir(directory, { withFileTypes: true })) {
    const relative = prefix ? `${prefix}/${entry.name}` : entry.name;
    const full = path.join(directory, entry.name);
    if (entry.isDirectory()) await addDirectory(full, relative);
    else zip.file(relative, await fs.readFile(full));
  }
}
await addDirectory(source);
await fs.mkdir(path.dirname(output), { recursive: true });
await fs.writeFile(output, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 9 } }));
console.log(JSON.stringify({ valid: true, output, files: Object.keys(zip.files) }, null, 2));
