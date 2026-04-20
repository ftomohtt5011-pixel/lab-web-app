import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.chart.marker import Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font as DrawingFont
from openpyxl.chart.text import RichText
from openpyxl.drawing.colors import ColorChoice
import re
import io
import csv
import os

# ==========================================
# 共通の補助関数
# ==========================================

def natural_key(filename):
    return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', filename)]

def smart_convert(value):
    if value is None: return ""
    if isinstance(value, (int, float)): return value
    if isinstance(value, str):
        value = re.sub(r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]', '', value)
        clean_val = value.strip().replace(',', '')
        try:
            f_val = float(clean_val)
            if f_val.is_integer(): return int(f_val)
            return f_val
        except (ValueError, TypeError):
            return value
    return value

def read_csv_flexibly(uploaded_file, encoding):
    data_rows = []
    try:
        text = uploaded_file.getvalue().decode(encoding, errors='ignore')
        f = io.StringIO(text)
        sample = f.read(1024)
        f.seek(0)
        delimiter = '\t' if sample.count('\t') > sample.count(',') else ','
        reader = csv.reader(f, delimiter=delimiter)
        for row in reader:
            converted_row = [smart_convert(cell) for cell in row]
            data_rows.append(converted_row)
        if not data_rows: return None
        return pd.DataFrame(data_rows)
    except:
        return None

def _ensure_spPr(obj):
    if obj.graphicalProperties is None: obj.graphicalProperties = GraphicalProperties()
    if obj.graphicalProperties.line is None: obj.graphicalProperties.line = LineProperties()
    return obj.graphicalProperties

def _ensure_chart_spPr(chart_obj):
    if chart_obj.graphical_properties is None: chart_obj.graphical_properties = GraphicalProperties()
    if chart_obj.graphical_properties.line is None: chart_obj.graphical_properties.line = LineProperties()
    return chart_obj.graphical_properties

def _set_axis_font(axis, font_name="Times New Roman", size_pt=11):
    font = DrawingFont(typeface=font_name)
    cp = CharacterProperties(latin=font, sz=size_pt * 100, solidFill=ColorChoice(srgbClr="000000"))
    pp = ParagraphProperties(defRPr=cp)
    rt = RichText(p=[Paragraph(pPr=pp, endParaRPr=cp)])
    axis.txPr = rt
    axis.textProperties = rt

def apply_chart_formatting(chart):
    """グラフの軸・目盛り線・枠線の共通フォーマット処理"""
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    
    chart.x_axis.majorGridlines = None
    chart.y_axis.majorGridlines = None
    
    spPr_x = _ensure_spPr(chart.x_axis)
    spPr_x.line.solidFill = "000000"
    spPr_x.line.width = 12700  
    
    spPr_y = _ensure_spPr(chart.y_axis)
    spPr_y.line.solidFill = "000000"
    spPr_y.line.width = 12700  

    spPr_plot = _ensure_spPr(chart.plot_area)
    spPr_plot.line.solidFill = "000000"
    spPr_plot.line.width = 12700

    spPr_chart = _ensure_chart_spPr(chart)
    spPr_chart.line.noFill = True

def parse_segments(lines):
    segments = {}
    current_seg = None
    start_idx = 0
    for i, line in enumerate(lines):
        if "Potential" in line:
            start_idx = i + 1
            break
    for line in lines[start_idx:]:
        line = line.strip()
        m = re.search(r"Segment\s+(\d+)", line)
        if m and "Potential" not in line:
            current_seg = int(m.group(1))
            segments[current_seg] = []
            continue
        if current_seg is not None:
            parts = line.split(',')
            if len(parts) >= 2:
                try:
                    segments[current_seg].append((float(parts[0]), float(parts[1])))
                except: continue
    return segments

# ==========================================
# WebアプリUI
# ==========================================
st.set_page_config(page_title="Lab Data Master", page_icon="🧪", layout="wide")

st.markdown("""
    <style>
    .main { background-color: #f8f9fa; }
    .stButton>button { width: 100%; border-radius: 5px; height: 3em; font-weight: bold; }
    .stSubheader { color: #1f77b4; border-left: 5px solid #1f77b4; padding-left: 10px; }
    </style>
    """, unsafe_allow_html=True)

st.title("🧪 Lab Data Master")

tab1, tab2, tab3 = st.tabs(["📁 CSV結合・Excel変換", "📊 分光法グラフ", "⚡ CV/LSVグラフ"])

# --- TAB 1: CSV結合 ---
with tab1:
    st.subheader("CSV結合 (Excelブック変換)")
    files_merge = st.file_uploader("CSVファイルを選択", type="csv", accept_multiple_files=True, key="merge")
    if files_merge:
        if st.button("Excelへ統合して変換", type="primary"):
            with st.spinner("結合中..."):
                files_merge.sort(key=lambda x: natural_key(x.name))
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    writer.book.formats[0].set_font_name('游ゴシック')
                    used_names = {}
                    for f in files_merge:
                        base = os.path.splitext(f.name)[0]
                        df = None
                        for enc in ['utf-8', 'cp932', 'utf-16']:
                            df = read_csv_flexibly(f, enc)
                            if df is not None: break
                        
                        s_name = re.sub(r'[\\|/|:|?|\*|\[|\]]', '_', base)[:31]
                        if s_name in used_names:
                            used_names[s_name] += 1
                            s_name = f"{s_name[:28]}_{used_names[s_name]}"
                        else: used_names[s_name] = 1
                        
                        df.to_excel(writer, sheet_name=s_name, index=False, header=False)
                
                out_bytes = output.getvalue()
                filename = "merged_data.xlsx"
                st.success("✅ 結合完了！下のボタンからダウンロードしてください。")
                st.download_button("📥 Excelをダウンロード", out_bytes, filename, type="primary")

# --- TAB 2: 分光法 ---
with tab2:
    st.subheader("分光法グラフ挿入")
    f_spec = st.file_uploader("Excelを選択", type="xlsx", key="spec_ui")
    if f_spec:
        if st.button("XYDATAからグラフ作成", type="primary"):
            with st.spinner("グラフ作成中..."):
                wb = openpyxl.load_workbook(f_spec)
                for sheet in wb.worksheets:
                    start_r = None
                    for r in range(1, sheet.max_row + 1):
                        if str(sheet.cell(row=r, column=1).value).strip() == "XYDATA":
                            start_r = r; break
                    if start_r:
                        d_start = start_r + 1
                        d_end = d_start
                        while d_end <= sheet.max_row and isinstance(sheet.cell(row=d_end, column=1).value, (int, float)):
                            d_end += 1
                        d_end -= 1
                        
                        chart = ScatterChart()
                        chart.varyColors = False 
                        chart.scatterStyle = "smoothMarker"
                        chart.legend = None
                        chart.x_axis.majorTickMark = "out"
                        chart.y_axis.majorTickMark = "out"
                        
                        apply_chart_formatting(chart)
                        _set_axis_font(chart.x_axis)
                        _set_axis_font(chart.y_axis)
                        
                        x = Reference(sheet, min_col=1, min_row=d_start, max_row=d_end)
                        y = Reference(sheet, min_col=2, min_row=d_start, max_row=d_end)
                        ser = Series(y, x)
                        
                        ser.smooth = True
                        ser.marker = Marker(symbol="none")
                        ser.graphicalProperties.line.solidFill = "000000"
                        ser.graphicalProperties.line.width = 19050
                        
                        chart.series.append(ser)
                        sheet.add_chart(chart, "E2")
                
                out_spec = io.BytesIO(); wb.save(out_spec)
                out_bytes = out_spec.getvalue()
                filename = f"{f_spec.name.replace('.xlsx', '')}_graph.xlsx"
                
                st.success("✅ グラフの作成が完了しました！下のボタンからダウンロードしてください。")
                st.download_button("📥 グラフ付きExcelをダウンロード", out_bytes, filename)

# --- TAB 3: CV/LSV ---
with tab3:
    st.subheader("CV / LSV グラフ挿入")
    f_cv = st.file_uploader("Excelを選択", type="xlsx", key="cv_ui")
    if f_cv:
        df_cv = pd.read_excel(f_cv, sheet_name=0, header=None)
        segs = parse_segments([",".join([str(v) for v in r if pd.notnull(v)]) for _, r in df_cv.iterrows()])
        if segs:
            max_c = len(segs)//2 + (len(segs)%2)
            choices = st.multiselect("グラフ化するサイクル", [f"Cycle {i+1}" for i in range(max_c)])
            if choices and st.button("CVグラフを作成", type="primary"):
                with st.spinner("グラフ作成中..."):
                    wb = openpyxl.load_workbook(f_cv)
                    idx_list = [int(c.replace("Cycle ",""))-1 for c in choices]
                    for ws in wb.worksheets:
                        chart = ScatterChart()
                        chart.varyColors = False
                        chart.scatterStyle = "smoothMarker"
                        chart.legend = None
                        
                        chart.y_axis.scaling.orientation = "maxMin" 
                        chart.x_axis.tickLblPos = "high"; chart.x_axis.crosses = "max"
                        chart.x_axis.majorTickMark = "out"
                        chart.y_axis.majorTickMark = "out"
                        
                        apply_chart_formatting(chart)
                        _set_axis_font(chart.x_axis, size_pt=10)
                        _set_axis_font(chart.y_axis, size_pt=10)
                        
                        col = 11
                        for idx in idx_list:
                            data = []
                            for sid in [idx*2+1, idx*2+2]:
                                if sid in segs: data.extend(segs[sid])
                            if data:
                                ws.cell(row=1, column=col, value=f"C{idx+1}_V")
                                ws.cell(row=1, column=col+1, value=f"C{idx+1}_A")
                                for i, (vx, vy) in enumerate(data, 2):
                                    ws.cell(row=i, column=col, value=vx)
                                    ws.cell(row=i, column=col+1, value=vy)
                                xr = Reference(ws, min_col=col, min_row=2, max_row=len(data)+1)
                                yr = Reference(ws, min_col=col+1, min_row=2, max_row=len(data)+1)
                                s = Series(yr, xr)
                                
                                s.smooth = True
                                s.marker = Marker(symbol="none")
                                s.graphicalProperties.line.solidFill = "000000"
                                s.graphicalProperties.line.width = 19050
                                
                                chart.series.append(s); col += 2
                        ws.add_chart(chart, "E5")
                    
                    out_cv = io.BytesIO(); wb.save(out_cv)
                    out_bytes = out_cv.getvalue()
                    filename = f"{f_cv.name.replace('.xlsx', '')}_cv_graph.xlsx"
                    
                    st.success("✅ グラフの作成が完了しました！下のボタンからダウンロードしてください。")
                    st.download_button("📥 CVグラフをダウンロード", out_bytes, filename)