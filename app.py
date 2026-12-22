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
# Word 排版工具
# ============================================================

def set_cell_background(cell, hex_color):
    shading_elm = parse_xml(
        f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'
