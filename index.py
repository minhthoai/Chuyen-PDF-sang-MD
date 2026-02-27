import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import PyPDF2
import os
from pathlib import Path
from pptx import Presentation
from docx import Document
import pandas as pd

class DocumentToMarkdownConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("Document to Markdown Converter")
        self.root.geometry("700x500")
        self.root.resizable(False, False)
        
        # Biến lưu trữ
        self.files = []
        
        # Tạo giao diện
        self.create_widgets()
        
    def create_widgets(self):
        # Header
        header_frame = tk.Frame(self.root, bg="#2c3e50", height=80)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)
        
        title_label = tk.Label(
            header_frame,
            text="Document to Markdown Converter",
            font=("Arial", 20, "bold"),
            bg="#2c3e50",
            fg="white"
        )
        title_label.pack(pady=20)
        
        # Main content
        content_frame = tk.Frame(self.root, padx=20, pady=20)
        content_frame.pack(fill=tk.BOTH, expand=True)
        
        # File selection area
        file_frame = tk.LabelFrame(
            content_frame,
            text="Chọn file (PDF, PPTX, DOCX, XLSX, XLS)",
            font=("Arial", 11, "bold"),
            padx=10,
            pady=10
        )
        file_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # Listbox với scrollbar
        listbox_frame = tk.Frame(file_frame)
        listbox_frame.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = tk.Scrollbar(listbox_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.file_listbox = tk.Listbox(
            listbox_frame,
            font=("Arial", 10),
            yscrollcommand=scrollbar.set,
            selectmode=tk.EXTENDED
        )
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.file_listbox.yview)
        
        # Buttons
        button_frame = tk.Frame(file_frame)
        button_frame.pack(fill=tk.X, pady=(10, 0))
        
        add_btn = tk.Button(
            button_frame,
            text="Thêm file",
            command=self.add_files,
            bg="#3498db",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=15,
            pady=5,
            cursor="hand2"
        )
        add_btn.pack(side=tk.LEFT, padx=(0, 5))
        
        remove_btn = tk.Button(
            button_frame,
            text="Xóa file đã chọn",
            command=self.remove_selected,
            bg="#e74c3c",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=15,
            pady=5,
            cursor="hand2"
        )
        remove_btn.pack(side=tk.LEFT, padx=5)
        
        clear_btn = tk.Button(
            button_frame,
            text="Xóa tất cả",
            command=self.clear_all,
            bg="#95a5a6",
            fg="white",
            font=("Arial", 10, "bold"),
            padx=15,
            pady=5,
            cursor="hand2"
        )
        clear_btn.pack(side=tk.LEFT, padx=5)
        
        # Progress bar
        self.progress = ttk.Progressbar(
            content_frame,
            mode='determinate',
            length=300
        )
        self.progress.pack(fill=tk.X, pady=(0, 10))
        
        # Status label
        self.status_label = tk.Label(
            content_frame,
            text="Sẵn sàng chuyển đổi",
            font=("Arial", 9),
            fg="#7f8c8d"
        )
        self.status_label.pack(pady=(0, 10))
        
        # Convert button
        convert_btn = tk.Button(
            content_frame,
            text="Chuyển đổi sang Markdown",
            command=self.convert_files,
            bg="#27ae60",
            fg="white",
            font=("Arial", 12, "bold"),
            padx=30,
            pady=10,
            cursor="hand2"
        )
        convert_btn.pack()
        
    def add_files(self):
        files = filedialog.askopenfilenames(
            title="Chọn file",
            filetypes=[
                ("All supported", "*.pdf *.pptx *.docx *.xlsx *.xls"),
                ("PDF files", "*.pdf"),
                ("PowerPoint files", "*.pptx"),
                ("Word files", "*.docx"),
                ("Excel files", "*.xlsx *.xls"),
                ("All files", "*.*")
            ]
        )
        
        for file in files:
            if file not in self.files:
                self.files.append(file)
                filename = os.path.basename(file)
                file_ext = Path(file).suffix.upper()
                self.file_listbox.insert(tk.END, f"{filename} [{file_ext}]")
        
        self.update_status(f"Đã thêm {len(files)} file")
    
    def remove_selected(self):
        selected = self.file_listbox.curselection()
        for index in reversed(selected):
            self.file_listbox.delete(index)
            del self.files[index]
        
        self.update_status(f"Đã xóa {len(selected)} file")
    
    def clear_all(self):
        self.file_listbox.delete(0, tk.END)
        self.files.clear()
        self.update_status("Đã xóa tất cả file")
    
    def update_status(self, message):
        self.status_label.config(text=message)
        self.root.update()
    
    def pdf_to_markdown(self, pdf_path):
        try:
            with open(pdf_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                markdown_content = []
                
                # Thêm tiêu đề
                filename = Path(pdf_path).stem
                markdown_content.append(f"# {filename}\n\n")
                
                # Đọc từng trang
                for page_num, page in enumerate(pdf_reader.pages, 1):
                    text = page.extract_text()
                    
                    if text.strip():
                        markdown_content.append(f"## Trang {page_num}\n\n")
                        markdown_content.append(text)
                        markdown_content.append("\n\n---\n\n")
                
                return ''.join(markdown_content)
        
        except Exception as e:
            raise Exception(f"Lỗi khi đọc PDF: {str(e)}")
    
    def pptx_to_markdown(self, pptx_path):
        try:
            prs = Presentation(pptx_path)
            markdown_content = []
            
            # Thêm tiêu đề
            filename = Path(pptx_path).stem
            markdown_content.append(f"# {filename}\n\n")
            
            # Đọc từng slide
            for slide_num, slide in enumerate(prs.slides, 1):
                markdown_content.append(f"## Slide {slide_num}\n\n")
                
                # Đọc text từ các shapes
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        # Nếu là tiêu đề
                        if shape == slide.shapes.title:
                            markdown_content.append(f"### {shape.text}\n\n")
                        else:
                            markdown_content.append(f"{shape.text}\n\n")
                
                markdown_content.append("---\n\n")
            
            return ''.join(markdown_content)
        
        except Exception as e:
            raise Exception(f"Lỗi khi đọc PPTX: {str(e)}")
    
    def docx_to_markdown(self, docx_path):
        try:
            doc = Document(docx_path)
            markdown_content = []
            
            # Thêm tiêu đề
            filename = Path(docx_path).stem
            markdown_content.append(f"# {filename}\n\n")
            
            # Đọc từng paragraph
            for para in doc.paragraphs:
                text = para.text.strip()
                if text:
                    # Xử lý heading
                    if para.style.name.startswith('Heading'):
                        level = para.style.name.replace('Heading ', '')
                        try:
                            level_num = int(level)
                            markdown_content.append(f"{'#' * (level_num + 1)} {text}\n\n")
                        except:
                            markdown_content.append(f"{text}\n\n")
                    else:
                        markdown_content.append(f"{text}\n\n")
            
            # Đọc tables
            for table_num, table in enumerate(doc.tables, 1):
                markdown_content.append(f"\n### Bảng {table_num}\n\n")
                
                # Header row
                if table.rows:
                    header_cells = table.rows[0].cells
                    markdown_content.append("| " + " | ".join(cell.text.strip() for cell in header_cells) + " |\n")
                    markdown_content.append("| " + " | ".join(["---"] * len(header_cells)) + " |\n")
                    
                    # Data rows
                    for row in table.rows[1:]:
                        markdown_content.append("| " + " | ".join(cell.text.strip() for cell in row.cells) + " |\n")
                    
                    markdown_content.append("\n")
            
            return ''.join(markdown_content)
        
        except Exception as e:
            raise Exception(f"Lỗi khi đọc DOCX: {str(e)}")
    
    def excel_to_markdown(self, excel_path):
        try:
            # Đọc tất cả sheets
            excel_file = pd.ExcelFile(excel_path)
            markdown_content = []
            
            # Thêm tiêu đề
            filename = Path(excel_path).stem
            markdown_content.append(f"# {filename}\n\n")
            
            # Xử lý từng sheet
            for sheet_name in excel_file.sheet_names:
                df = pd.read_excel(excel_file, sheet_name=sheet_name)
                
                # Bỏ qua sheet rỗng
                if df.empty:
                    continue
                
                markdown_content.append(f"## Sheet: {sheet_name}\n\n")
                
                # Chuyển DataFrame sang Markdown table
                # Replace NaN values with empty string
                df = df.fillna('')
                
                # Tạo header
                headers = df.columns.tolist()
                markdown_content.append("| " + " | ".join(str(h) for h in headers) + " |\n")
                markdown_content.append("| " + " | ".join(["---"] * len(headers)) + " |\n")
                
                # Tạo rows
                for _, row in df.iterrows():
                    row_data = [str(val) if val != '' else ' ' for val in row]
                    markdown_content.append("| " + " | ".join(row_data) + " |\n")
                
                markdown_content.append("\n---\n\n")
            
            return ''.join(markdown_content)
        
        except Exception as e:
            raise Exception(f"Lỗi khi đọc Excel: {str(e)}")
    
    def convert_file(self, file_path):
        """Chuyển đổi file dựa trên extension"""
        ext = Path(file_path).suffix.lower()
        
        if ext == '.pdf':
            return self.pdf_to_markdown(file_path)
        elif ext == '.pptx':
            return self.pptx_to_markdown(file_path)
        elif ext == '.docx':
            return self.docx_to_markdown(file_path)
        elif ext in ['.xlsx', '.xls']:
            return self.excel_to_markdown(file_path)
        else:
            raise Exception(f"Định dạng file không được hỗ trợ: {ext}")
    
    def convert_files(self):
        if not self.files:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn ít nhất một file!")
            return
        
        # Chọn thư mục lưu file
        output_dir = filedialog.askdirectory(title="Chọn thư mục lưu file Markdown")
        
        if not output_dir:
            return
        
        total_files = len(self.files)
        self.progress['maximum'] = total_files
        self.progress['value'] = 0
        
        success_count = 0
        error_count = 0
        error_messages = []
        
        for i, file_path in enumerate(self.files, 1):
            try:
                self.update_status(f"Đang chuyển đổi {i}/{total_files}: {os.path.basename(file_path)}")
                
                # Chuyển đổi file sang Markdown
                markdown_content = self.convert_file(file_path)
                
                # Lưu file Markdown
                output_filename = Path(file_path).stem + ".md"
                output_path = os.path.join(output_dir, output_filename)
                
                with open(output_path, 'w', encoding='utf-8') as f:
                    f.write(markdown_content)
                
                success_count += 1
                self.progress['value'] = i
                
            except Exception as e:
                error_count += 1
                error_msg = f"{os.path.basename(file_path)}: {str(e)}"
                error_messages.append(error_msg)
                print(f"Lỗi khi chuyển đổi {file_path}: {str(e)}")
        
        self.progress['value'] = total_files
        
        # Hiển thị kết quả
        result_message = f"Hoàn thành!\n\n"
        result_message += f"✓ Thành công: {success_count} file\n"
        if error_count > 0:
            result_message += f"✗ Lỗi: {error_count} file\n\n"
            result_message += "Chi tiết lỗi:\n" + "\n".join(error_messages[:5])
            if len(error_messages) > 5:
                result_message += f"\n... và {len(error_messages) - 5} lỗi khác"
        
        messagebox.showinfo("Kết quả", result_message)
        self.update_status(f"Đã chuyển đổi {success_count}/{total_files} file thành công")

def main():
    root = tk.Tk()
    app = DocumentToMarkdownConverter(root)
    root.mainloop()

if __name__ == "__main__":
    main()