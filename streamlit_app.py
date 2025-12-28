import streamlit as st
import pandas as pd
from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
import re
from io import BytesIO
from docx import Document
from fuzzywuzzy import fuzz
import time
import os
import subprocess

# --- CẤU HÌNH TRANG & GIAO DIỆN ---
st.set_page_config(page_title="Outline Research Tool", layout="wide")

# Cài đặt Playwright browser nếu chưa có (Hack cho Streamlit Cloud)
@st.cache_resource
def install_playwright():
    subprocess.run(["playwright", "install", "chromium"])

try:
    install_playwright()
except:
    pass

# CSS tùy chỉnh theo yêu cầu
st.markdown("""
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Lexend:wght@300;400;600&display=swap');
        
        html, body, [class*="css"] {
            font-family: 'Lexend', sans-serif;
            background-color: #FFFFFF;
            color: #333333;
        }
        
        /* Ẩn Header, Footer, Menu mặc định của Streamlit */
        header {visibility: hidden;}
        #MainMenu {visibility: hidden;}
        footer {visibility: hidden;}
        
        /* Màu chủ đạo */
        .stButton>button {
            background-color: #FC6E20;
            color: white;
            border: none;
            border-radius: 5px;
            font-family: 'Lexend', sans-serif;
            font-weight: 600;
        }
        .stButton>button:hover {
            background-color: #e55e15;
            color: white;
        }
        
        h1, h2, h3 {
            color: #FC6E20 !important;
        }
        
        /* Input text area */
        .stTextArea textarea {
            border: 1px solid #ddd;
        }
    </style>
""", unsafe_allow_html=True)

# --- CÁC HÀM XỬ LÝ ---

def clean_html(soup):
    """Loại bỏ rác: Menu, Footer, Sidebar, Ads"""
    for tag in soup(['script', 'style', 'nav', 'footer', 'aside', 'iframe', 'svg']):
        tag.decompose()
    
    # Loại bỏ theo class/id phổ biến thường chứa nội dung không chính
    noise_patterns = re.compile(r'sidebar|menu|footer|related|comment|breadcrumb|header|auth|login|signup|popup|modal', re.I)
    for tag in soup.find_all(attrs={"class": noise_patterns}):
        tag.decompose()
    for tag in soup.find_all(attrs={"id": noise_patterns}):
        tag.decompose()
        
    return soup

def scrape_url_playwright(url):
    """Cào dữ liệu dùng Playwright để xử lý JS/Firewall"""
    data = {
        "url": url,
        "title": "",
        "description": "",
        "h1": [],
        "h2": [],
        "h3": []
    }
    
    try:
        with sync_playwright() as p:
            # Giả lập browser thật để tránh block
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36"
            )
            page = context.new_page()
            
            try:
                page.goto(url, timeout=60000, wait_until="domcontentloaded")
                # Đợi một chút cho JS load hoàn toàn
                page.wait_for_timeout(2000) 
                content = page.content()
            except Exception as e:
                return None # Lỗi load trang

            browser.close()
            
            soup = BeautifulSoup(content, 'html.parser')
            
            # Lấy Meta trước khi clean
            if soup.title:
                data['title'] = soup.title.string.strip()
            
            meta_desc = soup.find('meta', attrs={'name': 'description'})
            if meta_desc and meta_desc.get('content'):
                data['description'] = meta_desc['content'].strip()
            
            # Clean HTML rác
            soup = clean_html(soup)
            
            # Lấy Headings
            data['h1'] = [h.get_text().strip() for h in soup.find_all('h1') if h.get_text().strip()]
            data['h2'] = [h.get_text().strip() for h in soup.find_all('h2') if h.get_text().strip()]
            data['h3'] = [h.get_text().strip() for h in soup.find_all('h3') if h.get_text().strip()]
            
            return data
            
    except Exception as e:
        return None

def generate_outline_proposal(all_data):
    """Tạo đề xuất outline dựa trên sự trùng lặp H2"""
    all_h2 = []
    for item in all_data:
        all_h2.extend(item['h2'])
    
    if not all_h2:
        return "Không tìm thấy thẻ H2 nào để đề xuất."

    # Gom nhóm các H2 tương tự nhau (Fuzzy matching)
    unique_topics = []
    
    # Danh sách từ khóa rác cần loại bỏ
    stop_words = ['bài viết', 'liên quan', 'trả lời', 'bình luận', 'đăng nhập', 'share', 'tác giả', 'menu']

    for h2 in all_h2:
        # Bỏ qua nếu chứa từ khóa rác
        if any(w in h2.lower() for w in stop_words):
            continue
        if len(h2) < 5: # Bỏ qua quá ngắn
            continue

        found = False
        for i, topic in enumerate(unique_topics):
            # Nếu giống nhau > 70% thì coi là cùng 1 ý
            if fuzz.ratio(h2.lower(), topic['text'].lower()) > 70:
                unique_topics[i]['count'] += 1
                found = True
                break
        
        if not found:
            unique_topics.append({'text': h2, 'count': 1})
    
    # Sắp xếp theo độ phổ biến (xuất hiện nhiều nhất lên đầu)
    sorted_topics = sorted(unique_topics, key=lambda x: x['count'], reverse=True)
    
    outline_text = "OUTLINE ĐỀ XUẤT (Dựa trên tần suất xuất hiện):\n"
    for topic in sorted_topics:
        priority = " (Cao)" if topic['count'] >= 2 else ""
        outline_text += f"- {topic['text']}{priority}\n"
        
    return outline_text

# --- XỬ LÝ FILE EXPORT ---

def create_docx(outline, all_data):
    doc = Document()
    doc.add_heading('Outline Research Report', 0)
    
    doc.add_heading('1. Outline Đề Xuất', level=1)
    doc.add_paragraph(outline)
    
    doc.add_heading('2. Chi tiết đối thủ', level=1)
    
    for i, item in enumerate(all_data):
        doc.add_heading(f"URL {i+1}: {item['url']}", level=2)
        doc.add_paragraph(f"Title: {item['title']}")
        doc.add_paragraph(f"Desc: {item['description']}")
        
        if item['h1']:
            doc.add_paragraph("H1: " + " | ".join(item['h1']), style='List Bullet')
        
        doc.add_heading("H2 List:", level=3)
        for h2 in item['h2']:
             doc.add_paragraph(h2, style='List Bullet')
             
        doc.add_heading("H3 List:", level=3)
        for h3 in item['h3']:
             doc.add_paragraph(h3, style='List Bullet')
        doc.add_paragraph("-" * 20)
        
    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def create_excel(outline, all_data):
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        # Sheet 1: Outline Research (Raw Data)
        rows = []
        for i, item in enumerate(all_data):
            # Flatten H2/H3 for CSV view
            h2_str = "\n".join(item['h2'])
            rows.append({
                "No.": i + 1,
                "URL": item['url'],
                "Title SEO": item['title'],
                "Meta Description": item['description'],
                "Headings (H2)": h2_str
            })
        
        df_research = pd.DataFrame(rows)
        df_research.to_excel(writer, sheet_name='Outline Research', index=False)
        
        # Sheet 2: Outline Recommend
        outline_lines = outline.split('\n')
        df_recommend = pd.DataFrame(outline_lines, columns=["Proposed Heading"])
        df_recommend.to_excel(writer, sheet_name='Outline Recommend', index=False)
        
    buffer.seek(0)
    return buffer

# --- LOGIC CHÍNH CỦA APP ---

if 'result' not in st.session_state:
    st.session_state.result = None

def reset_app():
    st.session_state.result = None
    st.session_state.urls_input = ""

# Header UI
st.title("Outline Research Tool")
st.markdown("Tool chuyên dụng để quét Heading H1, H2, H3 của đối thủ - Hỗ trợ Web chặn Bot & JS")

# Kiểm tra trạng thái để hiển thị Input hay Result
if st.session_state.result is None:
    # Màn hình Input
    st.markdown("**Dán danh sách URL đối thủ (Mỗi dòng 1 link - Tối đa 10):**")
    urls_text = st.text_area("URLs", height=200, key="urls_input", label_visibility="collapsed")
    
    if st.button("Bắt đầu"):
        urls = [line.strip() for line in urls_text.split('\n') if line.strip()]
        
        if not urls:
            st.error("Vui lòng nhập ít nhất 1 URL.")
        elif len(urls) > 10:
            st.error("Vui lòng nhập tối đa 10 URL.")
        else:
            with st.spinner('Đang cào dữ liệu (Quá trình này có thể mất 30s - 1p do xử lý JavaScript)...'):
                results = []
                progress_bar = st.progress(0)
                
                for idx, url in enumerate(urls):
                    data = scrape_url_playwright(url)
                    if data:
                        results.append(data)
                    progress_bar.progress((idx + 1) / len(urls))
                
                if results:
                    outline_proposal = generate_outline_proposal(results)
                    st.session_state.result = {
                        "data": results,
                        "outline": outline_proposal
                    }
                    st.rerun() # Refresh để chuyển màn hình
                else:
                    st.error("Không cào được dữ liệu nào. Vui lòng kiểm tra lại đường dẫn.")

else:
    # Màn hình Kết quả
    res = st.session_state.result
    data_list = res['data']
    outline_text = res['outline']
    
    st.markdown("---")
    col1, col2 = st.columns([1, 1])
    
    with col1:
        st.subheader("Outline Đề Xuất")
        st.text_area("Proposed Outline", value=outline_text, height=400)
    
    with col2:
        st.subheader("Dữ liệu thô (SEO Title & Headings)")
        raw_text_display = ""
        for item in data_list:
            raw_text_display += f"URL: {item['url']}\nTITLE: {item['title']}\nDESC: {item['description']}\nHEADINGS:\n"
            for h in item['h2']:
                raw_text_display += f"- {h}\n"
            raw_text_display += "\n----------------\n"
        st.text_area("Raw Data", value=raw_text_display, height=400)

    st.markdown("---")
    
    # Khu vực nút bấm Action
    c1, c2, c3, c4 = st.columns(4)
    
    with c1:
        if st.button("Trở lại"):
            reset_app()
            st.rerun()
            
    with c2:
        # Nút copy thực tế trên web cần JS, streamlit native không hỗ trợ copy to clipboard trực tiếp, 
        # nên ta dùng code block phía trên để user tự copy hoặc để hiển thị.
        st.info("Dữ liệu đã sẵn sàng để sao chép ở khung trên.")

    with c3:
        # Xuất DOCX
        docx_file = create_docx(outline_text, data_list)
        st.download_button(
            label="Xuất file Docx",
            data=docx_file,
            file_name="outline_research.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        
    with c4:
        # Xuất Excel (Vì CSV không hỗ trợ nhiều Sheet như yêu cầu)
        excel_file = create_excel(outline_text, data_list)
        st.download_button(
            label="Xuất file Excel",
            data=excel_file,
            file_name="outline_research.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )