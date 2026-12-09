import { readFile, writeFile } from 'node:fs/promises';

const read = (file) => readFile(new URL(file, import.meta.url), 'utf8');
const [html, css, xlsx, app] = await Promise.all(
  ['src/index.html', 'src/styles.css', 'src/xlsx.js', 'src/app.js'].map(read)
);

const bundle = html
  .replace('<!-- styles -->', () => `<style>\n${css}</style>`)
  .replace('<!-- scripts -->', () => `<script>\n${xlsx}\n${app}</script>`);

await writeFile(new URL('index.html', import.meta.url), bundle);
