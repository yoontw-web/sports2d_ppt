@echo off
chcp 65001 > nul
echo ========================================
echo   영상 좌우반전 도구
echo ========================================
echo.
echo [1] videos_to_flip 폴더에 영상을 넣으세요
echo [2] 반전된 영상은 flipped_videos 폴더에 저장됩니다
echo.
pause
python "%~dp0flip_videos.py"
echo.
echo ========================================
echo   완료! flipped_videos 폴더를 확인하세요
echo ========================================
pause
