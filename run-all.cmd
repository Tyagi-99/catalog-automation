@echo off
cd /d %~dp0
start "Catalog Backend" cmd /k run-backend.cmd
start "Catalog Frontend" cmd /k run-frontend.cmd
