# thespace
a personal ai assistant that helps me with all my technical work which helps in making excel sheet , word file , ppt, collection of data from any website, which let me know the exact information which I need to be precised
import streamlit as st
import pandas as pd
import openpyxl
from docx import Document
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
import requests
from bs4 import BeautifulSoup
import yfinance as yf
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import re
from datetime import datetime
import json

class TechAssistAI:
    def __init__(self):
        self.name = "TechAssist AI"
        st.set_page_config(
            page_title="TechAssist AI",
            page_icon="🤖",
            layout="wide"
        )
    
    def create_excel(self, data, filename="output.xlsx"):
        """Create Excel file with advanced formatting"""
        df = pd.DataFrame(data)
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Data', index=False)
            worksheet = writer.sheets['Data']
            
            # Auto-adjust column widths
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
            
            # Add conditional formatting
            from openpyxl.styles import PatternFill, Font
            green_fill = PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid")
            red_fill = PatternFill(start_color="FFB6C1", end_color="FFB6C1", fill_type="solid")
            
            # Apply to numeric columns
            for col in range(1, len(df.columns) + 1):
                for row in range(2, len(df) + 2):
                    cell = worksheet.cell(row=row, column=col)
                    if isinstance(cell.value, (int, float)):
                        if cell.value > 0:
                            cell.fill = green_fill
                        else:
                            cell.fill = red_fill
            
            # Header formatting
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            for cell in worksheet[1]:
                cell.font = header_font
                cell.fill = header_fill
        
        output.seek(0)
        st.download_button(
            label=f"📊 Download {filename}",
            data=output.getvalue(),
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    def create_word(self, content, filename="report.docx"):
        """Create Word document"""
        doc = Document()
        
        # Title
        title = doc.add_heading(self.name + ' Report', 0)
        title.alignment = 1  # Center
        
        # Content
        for section in content:
            doc.add_heading(section['title'], level=1)
            doc.add_paragraph(section['text'])
            if 'table' in section:
                table = doc.add_table(rows=1, cols=len(section['table'][0]))
                table.style = 'Table Grid'
                for row_idx, row_data in enumerate(section['table']):
                    for col_idx, cell_data in enumerate(row_data):
                        table.cell(row_idx, col_idx).text = str(cell_data)
        
        output = BytesIO()
        doc.save(output)
        output.seek(0)
        
        st.download_button(
            label=f"📝 Download {filename}",
            data=output.getvalue(),
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    
    def create_ppt(self, slides_data, filename="presentation.pptx"):
        """Create PowerPoint presentation"""
        prs = Presentation()
        
        for slide_data in slides_data:
            slide_layout = prs.slide_layouts[1]  # Title and content
            slide = prs.slides.add_slide(slide_layout)
            
            title = slide.shapes.title
            title.text = slide_data['title']
            
            content = slide.placeholders[1]
            content.text = slide_data['content']
            
            # Add chart if provided
            if 'chart_data' in slide_data:
                chart_slide_layout = prs.slide_layouts[5]  # Blank
                chart_slide = prs.slides.add_slide(chart_slide_layout)
                chart_title = chart_slide.shapes.add_textbox(
                    Inches(1), Inches(0.5), Inches(8), Inches(1)
                )
                chart_title.text_frame.text = slide_data['title']
        
        output = BytesIO()
        prs.save(output)
        output.seek(0)
        
        st.download_button(
            label=f"📈 Download {filename}",
            data=output.getvalue(),
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
    
    def web_scraper(self, url, query=None):
        """Precise web scraping with query extraction"""
        try:
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'
            }
            response = requests.get(url, headers=headers, timeout=10)
            soup = BeautifulSoup(response.content, 'html.parser')
            
            if query:
                # Precise extraction based on query
                if 'price' in query.lower():
                    price_patterns = [
                        r'\$?[\d,]+\.?\d*\s*(USD|US|USD)?',
                        r'[\d,]+\.?\d*\s*(€|EUR|£|GBP|¥|JPY)',
                        r'price[:\s]*[\d,]+\.?\d*'
                    ]
                    text = soup.get_text()
                    for pattern in price_patterns:
                        matches = re.findall(pattern, text, re.IGNORECASE)
                        if matches:
                            return {"prices": matches[:5]}
                
                elif 'email' in query.lower():
                    emails = re.findall(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', soup.get_text())
                    return {"emails": list(set(emails))}
                
                elif 'phone' in query.lower():
                    phones = re.findall(r'[\+]?[1-9][\d]{0,15}', soup.get_text())
                    return {"phones": list(set(phones))}
                
                else:
                    # General text extraction
                    paragraphs = soup.find_all('p')
                    return {"content": [p.get_text(strip=True) for p in paragraphs[:10]]}
            
            return {"status": "success", "title": soup.title.string if soup.title else "No title"}
            
        except Exception as e:
            return {"error": str(e)}
    
    def stock_data(self, symbol):
        """Get precise stock data"""
        try:
            stock = yf.Ticker(symbol)
            info = stock.info
            hist = stock.history(period="1mo")
            
            data = {
                "symbol": symbol,
                "current_price": info.get('currentPrice'),
                "previous_close": info.get('previousClose'),
                "market_cap": info.get('marketCap'),
                "pe_ratio": info.get('trailingPE'),
                "history": hist[['Close']].tail(10).to_dict()
            }
            return data
        except:
            return {"error": f"Could not fetch data for {symbol}"}

def main():
    ai = TechAssistAI()
    
    st.title("🤖 TechAssist AI - Your Technical Assistant")
    st.markdown("---")
    
    # Sidebar navigation
    menu = st.sidebar.selectbox(
        "Choose your task:",
        ["📊 Excel Creator", "📝 Word Reports", "📈 PowerPoint", "🌐 Web Scraper", "📈 Stock Data"]
    )
    
    if menu == "📊 Excel Creator":
        st.header("📊 Excel Sheet Generator")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("Upload Data")
            uploaded_file = st.file_uploader("Choose CSV/Excel", type=['csv', 'xlsx'])
            if uploaded_file:
                df = pd.read_excel(uploaded_file) if uploaded_file.name.endswith('xlsx') else pd.read_csv(uploaded_file)
                st.dataframe(df)
                ai.create_excel(df.values.tolist(), "processed_data.xlsx")
        
        with col2:
            st.subheader("Manual Data Entry")
            cols = st.text_input("Column names (comma separated)", "Name,Age,Salary")
            rows = st.number_input("Number of rows", 1, 10, 5)
            data = []
            for i in range(rows):
                row = {}
                for col in cols.split(','):
                    row[col.strip()] = st.text_input(f"{col.strip()} {i+1}")
                if any(row.values()):
                    data.append(list(row.values()))
            
            if data and st.button("Generate Excel"):
                ai.create_excel(data)
    
    elif menu == "📝 Word Reports":
        st.header("📝 Word Document Creator")
        
        report_title = st.text_input("Report Title", "Technical Report")
        sections = []
        
        for i in range(3):  # 3 sections
            with st.expander(f"Section {i+1}"):
                title = st.text_input(f"Section {i+1} Title")
                content = st.text_area(f"Section {i+1} Content")
                if title and content:
                    sections.append({"title": title, "text": content})
        
        if st.button("Generate Word Document") and sections:
            ai.create_word(sections)
    
    elif menu == "📈 PowerPoint":
        st.header("📈 PowerPoint Presentation")
        
        num_slides = st.number_input("Number of slides", 1, 10, 3)
        slides = []
        
        for i in range(num_slides):
            with st.expander(f"Slide {i+1}"):
                title = st.text_input(f"Slide {i+1} Title")
                content = st.text_area(f"Slide {i+1} Content", height=100)
                if title and content:
                    slides.append({"title": title, "content": content})
        
        if st.button("Generate PPT") and slides:
            ai.create_ppt(slides)
    
    elif menu == "🌐 Web Scraper":
        st.header("🌐 Precise Web Data Extractor")
        
        col1, col2 = st.columns(2)
        
        with col1:
            url = st.text_input("Enter Website URL")
            query = st.text_input("What do you need? (price, email, phone, or leave empty)")
        
        if st.button("Extract Data") and url:
            with st.spinner("Extracting precise data..."):
                result = ai.web_scraper(url, query)
                st.json(result)
    
    elif menu == "📈 Stock Data":
        st.header("📈 Real-time Stock Information")
        
        symbol = st.text_input("Enter Stock Symbol (e.g., AAPL, TSLA)")
        if st.button("Get Stock Data") and symbol:
            with st.spinner("Fetching stock data..."):
                data = ai.stock_data(symbol)
                st.json(data)
                
                if "current_price" in data:
                    df = pd.DataFrame(list(data["history"].values()))
                    fig = px.line(df, x=df.index, y='Close', title=f"{symbol} Stock Price")
                    st.plotly_chart(fig)

if __name__ == "__main__":
    main()<img width="750" height="750" alt="Typesofinsurancejpg-1704887601603" src="https://github.com/user-attachments/assets/ada876d1-2aff-49e4-9bd4-49d3121c8780" />
