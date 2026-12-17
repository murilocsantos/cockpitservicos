@echo off
rem Rode depois de usar classe nova do Tailwind no Index.html (precisa do Node).
cd /d "%~dp0"
if not exist node_modules\tailwindcss call npm install --no-audit --no-fund || exit /b 1
call npx tailwindcss -c tailwind.config.cjs -i entrada.css -o saida.css --minify || exit /b 1
node injetar.mjs
