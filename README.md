# 🏊 游泳課報名與級數管理（Streamlit）

這是一個用 **Streamlit** 製作的簡單網頁工具：上傳學生名單（Excel），逐一設定**參加**/**不參加**與（若參加）**級數 0–5**，並可下載整理後的 Excel 檔（含 1/0、合計、各級數統計、下拉選單）。

## 線上部署（Streamlit Cloud）

1. 建一個 GitHub Repo，將本專案內容上傳。
2. 到 <https://share.streamlit.io/> 登入 → Deploy an app → 選此 repo 與 branch，**Main file path** 輸入：
   ```
   swim_enroll.py
   ```
3. （建議）加入密碼保護：在 Streamlit Cloud 的 **Settings → Secrets** 加入：
   ```toml
   APP_PASSWORD="請改成你的密碼"
   ```
4. 完成後會得到一個網址，分享給老師們即可。

> 秘密（Secrets）也可在本機 `.streamlit/secrets.toml` 設定（不應 commit）：
> ```toml
> APP_PASSWORD="你的密碼"
> ```

## 本機執行
```bash
pip install -r requirements.txt
streamlit run swim_enroll.py
```

## 資料格式
Excel 欄位需包含：**班級、座號、姓名、參加意願、級數**。  
- 參加意願：預設「參加」，匯出時會轉為 1/0（參加=1、不參加=0）。  
- 只能在「參加」時填級數（0–5）。  
- 下載檔最下方包含「合計」與「各級數人數」。

## 版權
MIT License
