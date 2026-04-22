# Render / GitHub 上傳版

## 這包是什麼
這是可直接上傳到 GitHub，再部署到 Render 的 Flask 專案。

## 重要
如果你把檔案存在本機資料夾，Render 預設檔案系統是暫時性的；服務重新部署或重啟後，檔案會消失。要保留上傳檔案，請在 Render Web Service 的 Advanced 設定中加一顆 Persistent Disk，並把 mount path 設為 `/opt/render/project/src/storage`。README 底下有步驟。

## Render 快速部署
1. 把本專案上傳到 GitHub
2. 到 Render 建立 Web Service，連結你的 GitHub repo
3. Render 會讀 `render.yaml`
4. 首次部署完成後，打開 `/login`

## GitHub CLI 上傳
git init
git add .
git commit -m "initial deploy"
git branch -M main
git remote add origin <你的 GitHub Repo URL>
git push -u origin main

預設帳號：
- admin / Admin@123456
- viewer / Viewer@123456
