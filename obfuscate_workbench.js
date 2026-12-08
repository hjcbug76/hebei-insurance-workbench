/**
 * 工作台脚本高强度混淆（javascript-obfuscator）。
 * 由 make_workbench.py 在生成保护版 HTML 时调用：
 *   node obfuscate_workbench.js <输入JS文件> <输出JS文件>
 *
 * 配置说明（现代浏览器环境，追求逆向成本）：
 * - controlFlowFlattening: 把顺序逻辑打散成 switch 状态机，肉眼无法顺着读
 * - stringArray + rc4: 所有字符串（含 data-mod、提示语）抽取并用 RC4 编码，搜索关键字失效
 * - selfDefending: 代码被格式化/改动即失效，防止美化后分析
 * - debugProtection: 打开 DevTools 触发无限 debugger，拖垮动态调试
 * - deadCodeInjection: 掺入永不执行的干扰代码
 *
 * 生成端依赖：npm install javascript-obfuscator（仅生成时需要，产物是纯 HTML 可离线查看）。
 */
const fs = require('fs');
const JavaScriptObfuscator = require('javascript-obfuscator');

const [, , inputPath, outputPath] = process.argv;
if (!inputPath || !outputPath) {
  console.error('用法: node obfuscate_workbench.js <输入JS> <输出JS>');
  process.exit(1);
}

const code = fs.readFileSync(inputPath, 'utf8');
const result = JavaScriptObfuscator.obfuscate(code, {
  compact: true,
  controlFlowFlattening: true,
  controlFlowFlatteningThreshold: 0.9,
  deadCodeInjection: true,
  deadCodeInjectionThreshold: 0.5,
  stringArray: true,
  stringArrayEncoding: ['rc4'],
  stringArrayThreshold: 0.9,
  stringArrayWrappersCount: 2,
  stringArrayWrappersType: 'function',
  rotateStringArray: true,
  unicodeEscapeSequence: false,
  identifierNamesGenerator: 'hexadecimal',
  renameGlobals: false,
  selfDefending: true,
  debugProtection: true,
  debugProtectionInterval: 0,
  disableConsoleOutput: true,
  transformObjectKeys: true,
  splitStrings: true,
  splitStringsChunkLength: 6,
});

fs.writeFileSync(outputPath, result.getObfuscatedCode(), 'utf8');
console.log(`混淆完成: ${code.length} -> ${result.getObfuscatedCode().length} 字符`);
