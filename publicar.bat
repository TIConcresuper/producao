@echo off
rem Envia as alteracoes desta pasta para o GitHub. A pagina se atualiza em alguns minutos.
cd /d "%~dp0"
if not exist ".git" goto semgit
if not exist ".gitignore" goto semignore

git add -A
git diff --cached --quiet
if not errorlevel 1 goto enviar
echo Arquivos alterados:
git diff --cached --name-status
echo.
git commit -m "Atualizacao da pagina"
if errorlevel 1 goto erro

:enviar
git pull --rebase
if errorlevel 1 goto erro
git push
if errorlevel 1 goto erro
echo.
echo PRONTO. Aguarde alguns minutos e abra a pagina com Ctrl+F5.
pause
exit /b 0

:semgit
echo Esta pasta nao esta vinculada ao GitHub. Coloque este arquivo na pasta criada pelo "git clone".
pause
exit /b 1

:semignore
echo Falta o arquivo .gitignore, que impede o envio de planilhas. Copie-o do zip para esta pasta.
pause
exit /b 1

:erro
echo.
echo NAO FOI ENVIADO. Copie a mensagem acima e mande para o Claude.
pause
exit /b 1
