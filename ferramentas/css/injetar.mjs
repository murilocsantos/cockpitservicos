// Coloca saida.css no Index.html entre <!-- tailwind:inicio --> e <!-- tailwind:fim --> (o resto do arquivo não muda).
import fs from 'node:fs';
const arq = new URL('../../Index.html', import.meta.url), html = fs.readFileSync(arq, 'utf8');
const css = fs.readFileSync(new URL('./saida.css', import.meta.url), 'utf8').trim();
if (css.includes('<?') || /<\/style/i.test(css)) throw new Error('CSS com "<?" ou "</style": não pode ir para o template do Apps Script.');
const ini = html.indexOf('<!-- tailwind:inicio'), fim = html.indexOf('<!-- tailwind:fim -->');
if (ini < 0 || fim < ini) throw new Error('Marcadores tailwind:inicio/fim não encontrados no Index.html.');
const fimLinha = html.indexOf('\n', ini) + 1, nl = html[fimLinha - 2] === '\r' ? '\r\n' : '\n';
const novo = html.slice(0, fimLinha) + '    <style id="tailwind">' + css + '</style>' + nl + '    ' + html.slice(fim);
fs.writeFileSync(arq, novo);
console.log('CSS do Tailwind no Index.html: ' + css.length + ' caracteres.');
