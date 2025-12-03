@echo off
echo Rebuilding solution...
dotnet clean WordOverlayProofreader.sln
dotnet build WordOverlayProofreader.sln
echo Build complete!
pause