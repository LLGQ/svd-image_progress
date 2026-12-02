@echo off
chcp 65001 >nul
echo ============================================
echo  SVD 图像压缩实验：实验 -^> 绘图 -^> 报告 一键运行
echo  换图后请直接运行本脚本，保证图、表、报告一致
echo ============================================

"C:\Users\Administrator\miniconda3\envs\yolov8\python.exe" "%~dp0src\run_all.py" %*

echo.
echo 运行结束。若上面出现“错误”提示，请按提示先运行缺少的步骤。
pause
