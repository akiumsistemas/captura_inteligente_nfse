@echo off
title Servidor NFS-e - MB Contabilidade
echo ==========================================
echo   Iniciando o Motor do Robo NFS-e...
echo   Nao feche esta janela.
echo ==========================================

:: Inicia o servidor Node em segundo plano
start /B node --openssl-legacy-provider servidor.js

:: Aguarda 3 segundos para o servidor ligar
timeout /t 3 /nobreak >nul

:: Abre o navegador padrão direto na tela do sistema
start http://localhost:3000