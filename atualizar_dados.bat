@echo off
chcp 65001 > nul
title Atualizador de Dados - Balanço ASCOM 2026
echo ===================================================
echo     ATUALIZADOR DE DADOS — BALANÇO ASCOM 2026
echo ===================================================
echo.
echo Lendo planilhas .xlsx da pasta e atualizando a base do painel...
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0atualizar_dados.ps1"

echo.
echo ===================================================
echo Processo concluído! Pressione qualquer tecla para sair.
echo ===================================================
pause > nul
