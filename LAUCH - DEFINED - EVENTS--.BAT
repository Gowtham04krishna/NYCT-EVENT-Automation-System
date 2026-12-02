
@echo off
title MTA Bid Scraper
cd /d "%~dp0"
python mta_defined_events_scraper.py --events [0000571919,0000571946]
pause
