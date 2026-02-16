@echo off
REM ============================================================
REM  BULK INDEXER - Daily Auto-Run
REM  Schedule this in Windows Task Scheduler
REM ============================================================

cd /d "%~dp0"
python bulk_indexer.py --auto

REM Uncomment line below to keep window open after run:
REM pause
