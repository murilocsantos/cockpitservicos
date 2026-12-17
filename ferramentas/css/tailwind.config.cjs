// Gera o CSS do Tailwind 3.4 só com as classes que o Index.html usa (o site não carrega mais o Tailwind do CDN).
module.exports = { content: { relative: true, files: ['../../Index.html'] }, theme: { extend: {} }, plugins: [] };
