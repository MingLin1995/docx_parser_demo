# 建立虛擬環境（首次使用專案）

```bash
python3 -m venv venv
```

# 進入虛擬環境

```bash
source venv/bin/activate
```

# 退出虛擬環境

```bash
deactivate
```

# 安裝套件（首次使用專案或是有更新套件）

```basg
pip install -r requirements.txt
```

# 執行分析 docx

將 .docx 檔案放在本程式同目錄下的「docs」資料夾內

```bash
python3 main.py 檔案名稱.docx
```
