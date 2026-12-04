@echo off
chcp 936 >nul
setlocal
set "HERE=%~dp0"

rem ---------- 找 Python ----------
set "PYCMD="
if defined PYTHON set "PYCMD=%PYTHON%"
if not defined PYCMD if exist "D:\Software Package\Python\python.exe" set "PYCMD=D:\Software Package\Python\python.exe"
if not defined PYCMD for %%p in ("%LOCALAPPDATA%\Programs\Python\Python313\python.exe" "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" "C:\Python313\python.exe" "C:\Python312\python.exe" "C:\Python311\python.exe") do if not defined PYCMD if exist %%~p set "PYCMD=%%~p"
if not defined PYCMD ( where py >nul 2>nul && set "PYCMD=py -3" )
if not defined PYCMD ( where python >nul 2>nul && set "PYCMD=python" )
if not defined PYCMD (
  echo.
  echo [错误] 没找到 Python。请先安装 Python 3.9+ ^(python.org^)，安装时勾选 Add to PATH。
  echo        或设置环境变量 PYTHON 指向 python.exe。
  echo 按任意键关闭窗口 ...
  pause >nul
  exit /b 2
)
set PYTHONIOENCODING=gbk

rem ---------- 检查 pywin32 ----------
"%PYCMD%" -c "import win32com.client" >nul 2>nul
if errorlevel 1 (
  echo 首次运行：正在安装依赖 pywin32 ...
  "%PYCMD%" -m pip install --quiet pywin32
  if errorlevel 1 (
    echo [错误] pywin32 安装失败，请手动执行：  python -m pip install pywin32
    echo 按任意键关闭窗口 ...
    pause >nul
    exit /b 2
  )
)

echo ==============================================
echo   转工程图 - 批量零件工程图 / PDF 生成
echo ----------------------------------------------
echo   输入文件夹: %HERE%输入
echo   输出文件夹: %HERE%输出
echo   把 SLDPRT / STEP 零件放进「输入」文件夹，然后双击本文件。
echo ==============================================
echo.
"%PYCMD%" "%HERE%转工程图.py" --input "%HERE%输入" --output "%HERE%输出" %*
set RC=%ERRORLEVEL%
echo.
if "%RC%"=="0" echo 全部完成，文件在「输出」文件夹。
if "%RC%"=="1" echo 输入文件夹里没有零件，请先放入 SLDPRT 或 STEP 文件。
if "%RC%"=="3" echo 有零件转换失败，详情见「输出\转换日志.txt」。
if "%RC%"=="4" echo 已经有一个转换进程在运行，请等它结束。
echo 按任意键关闭窗口 ...
pause >nul
exit /b %RC%
