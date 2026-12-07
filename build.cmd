@echo off
set "BROWSERSLIST_IGNORE_OLD_DATA=1"
set "PATH=C:\Users\sandra.george\node18\node-v18.20.8-win-x64;%PATH%"
call gulp build %*
