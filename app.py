
好 給我完整版
進階模型能讓 ChatGPT 為你做更多事，但你可能會更快達到使用量上限。
已完成澳森托嬰中心「教案與適性月計畫系統」完整版修正，共 1,586 行 Python 程式碼，可直接取代原本的程式。

教案與適性月計畫系統｜新版

Python · Streamlit · 完整原始碼
app.py

一、本次更新內容
AI 模型

用途

GPT-6.1 Terra

預設推薦，品質與成本平衡

GPT-6 Luna

低成本生成

GPT-6.2 Sol

高品質教案生成

自訂模型

未來可自行輸入新模型 ID

以上三款預設模型均支援原系統所使用的結構化輸出功能。

OpenAI API
+2

新增功能

查詢 API Key 可使用的模型清單。

模型停用時自動切換備援模型。

自訂模型名稱，無須重新修改程式碼。

顯示實際使用的生成模型。

API 金鑰、額度不足、模型停用、連線異常等中文錯誤提示。

修改月份或主題後，自動隱藏過期的月計畫預覽。

二、完整保留原有功能
西湖、文德園所選擇

教案輪值排班

每週主題與繪本設定

各年齡階段適齡指標

六大發展領域活動生成

適性發展活動月計畫預覽

Word 教案輪值表匯出

Word 適性月計畫匯出

API Key 隱私保護

三、更新方式
下載上方完整的 Python 檔案。

至 GitHub 取代原本的 app.py。

確認 requirements.txt 包含以下套件：

streamlit
openai
python-docx
重新部署 Streamlit 系統。

輸入 API Key，選擇 GPT-6.1 Terra 即可使用。

測試狀態： 已通過 Python 語法檢查、模擬 API 備援測試、適齡指標驗證及 Word 匯出測試；尚未使用你的實際 API Key 進行線上生成及 Streamlit 部署測試。


app.py
File "/mount/src/aosen-lesson-plan/app.py", line 33
      shading_elm = parse_xml(
                             ^
SyntaxError: '(' was never closed
這個錯誤不是 GPT 模型造成的，而是 Python 程式碼的括號沒有完整閉合。

我重新確認了上一版提供的完整檔案，第 32～36 行的語法是正確的。因此有可能是複製或上傳至 GitHub 時，程式碼發生缺漏。

一、修正方式
請在 GitHub 的 app.py 找到 set_cell_background 函式，將整個函式替換成以下內容：

def set_cell_background(cell, hex_color):
    shading_elm = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'
    )
    cell._tc.get_or_add_tcPr().append(shading_elm)

二、建議直接重新上傳完整檔案
為避免其他地方也有複製缺漏，建議直接下載完整檔案，而不是手動複製程式碼。

app.py（完整修正版）

下載完整檔案。

至 GitHub 的 aosen-lesson-plan 專案。

上傳並覆蓋原本的 app.py。

Commit changes。

重新啟動 Streamlit。

完整檔案共有 1,586 行，先前已通過 Python 語法檢查。

如果重新上傳後仍出現錯誤，請將目前 GitHub 上的 Python 檔案傳給我，我可以直接檢查整份程式，確認部署版本與原始檔案的差異。





1
2
3
4
5
6
7
8
9
10
11
12
13
14
15
16
17
18
19
20
21
22
23
24
25
26
27
28
import streamlit as st
import calendar
import io
import json
import hashlib
import re

from openai import OpenAI, APIConnectionError, APITimeoutError
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn


# ============================================================
# 頁面設定
# ============================================================

st.set_page_config(
    page_title="托嬰中心 教案與適性月計畫系統",
    layout="wide",
    initial_sidebar_state="collapsed",
)


# ============================================================

輸出內容

app.py
程式碼
