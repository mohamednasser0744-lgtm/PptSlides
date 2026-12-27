@echo off
rem Run from "x64 Native Tools Command Prompt for VS 2022", inside ffgl\PptSlides
cl /nologo /LD /MD /O2 /EHsc /std:c++17 /utf-8 /DGLEW_STATIC /DWIN32 /D_WINDOWS /D_USRDLL ^
 /I..\source\lib /I..\deps\glew-2.1.0\include ^
 PptSlides.cpp ..\source\lib\FFGLSDK.cpp ^
 /Fe:PptSlides.dll /link /DEF:..\build\windows\FFGLPlugins.def ^
 ..\deps\glew-2.1.0\lib\Release\x64\glew32s.lib ^
 opengl32.lib user32.lib gdi32.lib ole32.lib windowscodecs.lib shlwapi.lib windowsapp.lib oleaut32.lib comsuppw.lib
if errorlevel 1 (echo BUILD FAILED) else (echo DONE: PptSlides.dll)
pause
