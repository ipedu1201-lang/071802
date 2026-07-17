import streamlit as st
import pandas as pd
import requests
import re
import os
import io
import tempfile
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ==========================================
# 1. 웹페이지 기본 설정 및 폰트 준비
# ==========================================
st.set_page_config(page_title="구글 문서 PDF 통합기", page_icon="📄")

@st.cache_resource
def load_fonts():
    """클라우드 서버에 한글 폰트가 없으면 네이버 서버에서 자동 다운로드 (글씨 깨짐 방지)"""
    font_path = "NanumGothic.ttf"
    font_bold_path = "NanumGothicBold.ttf"
    url_reg = "https://hangeul.pstatic.net/hangeul_static/webfont/NanumGothic/NanumGothic.ttf"
    url_bold = "https://hangeul.pstatic.net/hangeul_static/webfont/NanumGothic/NanumGothicBold.ttf"
    
    if not os.path.exists(font_path):
        with open(font_path, "wb") as f:
            f.write(requests.get(url_reg).content)
    if not os.path.exists(font_bold_path):
        with open(font_bold_path, "wb") as f:
            f.write(requests.get(url_bold).content)
            
    pdfmetrics.registerFont(TTFont('NanumGothic', font_path))
    pdfmetrics.registerFont(TTFont('NanumGothicBold', font_bold_path))

try:
    load_fonts()
except Exception as e:
    st.error(f"폰트 등록 오류: {e}")

# ==========================================
# 2. 문서 다운로드 및 PDF 합성 함수
# ==========================================
def download_doc_as_pdf(doc_id):
    url = f"https://docs.google.com/document/d/{doc_id}/export?format=pdf"
    try:
        r = requests.get(url, timeout=30)
        if r.status_code == 200 and b"%PDF" in r.content[:10]:
            return r.content
    except:
        return None
    return None

def overlay_student_id(pdf_bytes, student_id, out_path):
    original_pdf = PdfReader(io.BytesIO(pdf_bytes))
    writer = PdfWriter()
    
    first_page = original_pdf.pages[0]
    page_width = float(first_page.mediabox.right)
    page_height = float(first_page.mediabox.top)
    
    packet = io.BytesIO()
    can = canvas.Canvas(packet, pagesize=(page_width, page_height))
    
    font_size = 14
    can.setFont("NanumGothicBold", font_size)
    can.setFillColorRGB(0.1, 0.1, 0.8) # 진한 파란색
    
    text = f"학번: {student_id}"
    text_width = pdfmetrics.stringWidth(text, "NanumGothicBold", font_size)
    x_pos = page_width - text_width - 40
    y_pos = page_height - 40
    
    can.drawString(x_pos, y_pos, text)
    can.save()
    
    packet.seek(0)
    watermark_pdf = PdfReader(packet)
    watermark_page = watermark_pdf.pages[0]
    
    for i, page in enumerate(original_pdf.pages):
        if i == 0:
            page.merge_page(watermark_page)
        writer.add_page(page)
        
    with open(out_path, "wb") as f:
        writer.write(f)

# ==========================================
# 3. 웹페이지 화면 (UI) 구성
# ==========================================
st.title("📄 구글 문서 → 통합 PDF 변환기")
st.markdown("""
- **엑셀 파일**(`A열`: 학번, `B열`: 링크)을 업로드하세요.
- 학생의 문서를 **이미지/표 손상 없이** 가져와 우측 상단에 **학번을 각인**하고 하나로 합쳐줍니다.
""")

uploaded_files = st.file_uploader("📂 엑셀 파일(.xlsx) 업로드 (여러 개 동시 가능)", type=['xlsx'], accept_multiple_files=True)

if uploaded_files:
    if st.button("🚀 변환 시작", type="primary"):
        for uploaded_file in uploaded_files:
            file_name = os.path.splitext(uploaded_file.name)[0]
            st.subheader(f"📑 처리 중: {uploaded_file.name}")
            
            try:
                df = pd.read_excel(uploaded_file, header=None, usecols=[0, 1])
            except Exception as e:
                st.error(f"엑셀 읽기 오류: {e}")
                continue
            
            entries = []
            for _, row in df.iterrows():
                if pd.isna(row[0]) or pd.isna(row[1]): continue
                student_id = str(row[0]).strip()
                url = str(row[1]).strip()
                doc_match = re.search(r'/document/d/([a-zA-Z0-9_-]+)', url)
                if doc_match:
                    entries.append((student_id, doc_match.group(1)))
            
            if not entries:
                st.warning("유효한 링크를 찾지 못했습니다.")
                continue
            
            progress_bar = st.progress(0)
            status_text = st.empty()
            failed = []
            
            with tempfile.TemporaryDirectory() as tmp_dir:
                pdf_paths = []
                total = len(entries)
                
                for i, (student_id, doc_id) in enumerate(entries):
                    status_text.text(f"문서 다운로드 중... ({i+1}/{total}) : 학번 {student_id}")
                    safe_id = student_id.replace("/", "_")
                    out_path = os.path.join(tmp_dir, f"{safe_id}.pdf")
                    
                    pdf_bytes = download_doc_as_pdf(doc_id)
                    if not pdf_bytes:
                        failed.append(student_id)
                    else:
                        try:
                            overlay_student_id(pdf_bytes, student_id, out_path)
                            pdf_paths.append((student_id, out_path))
                        except Exception:
                            failed.append(student_id)
                    
                    progress_bar.progress((i + 1) / total)
                
                status_text.text("✨ PDF 병합 중...")
                
                if pdf_paths:
                    merger = PdfWriter()
                    for student_id, path in pdf_paths:
                        merger.append(path, outline_item=f"학번 {student_id}")
                    
                    out_stream = io.BytesIO()
                    merger.write(out_stream)
                    merger.close()
                    
                    status_text.success(f"✅ 변환 완료! (성공: {len(pdf_paths)}명 / 실패: {len(failed)}명)")
                    if failed:
                        st.warning(f"⚠️ 권한 없음 / 문서 삭제된 학번: {', '.join(failed)}")
                    
                    st.download_button(
                        label=f"💾 [{file_name}] 통합 PDF 다운로드",
                        data=out_stream.getvalue(),
                        file_name=f"{file_name}_통합문서.pdf",
                        mime="application/pdf",
                        key=file_name
                    )
                else:
                    status_text.empty()
                    st.error("변환에 성공한 문서가 없습니다.")
            st.divider()