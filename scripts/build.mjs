// 1) index.html 과 스크립트(converter.js, samples.js, config.local.js)를 하나의 HTML 파일로 합친다.
//    결과: dist/dn-request-converter.html — 메일·메신저로 전달해 더블클릭으로 바로 쓸 수 있음
// 2) Outlook 매크로를 VBA 편집기로 가져올 수 있는 형태(CP949, CRLF)로 만든다.
//    결과: outlook/import/ — 저장소에도 올려 두는 파일 (원본 outlook/*.bas 를 고치면 다시 실행)
import { readFileSync, writeFileSync, existsSync, mkdirSync } from 'node:fs';
import { createRequire } from 'node:module';
import { dirname, join, relative } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
let html = readFileSync(join(root, 'index.html'), 'utf8');

html = html.replace(/<script src="([^"]+)"><\/script>/g, (tag, src) => {
  const file = join(root, src);
  if (!existsSync(file)) {
    console.log(`- ${src} 없음 (건너뜀)`);
    return '';
  }
  console.log(`+ ${src} 포함`);
  const code = readFileSync(file, 'utf8').replace(/<\/script/gi, '<\\/script');
  return `<script>\n${code}\n</script>`;
});

mkdirSync(join(root, 'dist'), { recursive: true });
const out = join(root, 'dist', 'dn-request-converter.html');
writeFileSync(out, html);
console.log(`완료: ${out}`);

const { writeImportFiles } = createRequire(import.meta.url)('./outlook-files.js');
for (const file of writeImportFiles(root)) console.log(`완료: ${relative(root, file)}`);
