import os
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from tkinter import ttk
from docx import Document
from docxcompose.composer import Composer

class DocumentMergerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Vietcombank - Công cụ Tổng hợp Báo cáo Excel & Word")
        self.root.geometry("650x550")
        self.root.resizable(False, False)
        
        # Biến lưu trữ
        self.folder_path = tk.StringVar()
        self.folder_path.set("Chưa chọn thư mục nào...")
        self.file_type = tk.StringVar(value="Word (.docx)") # Chuyển Word lên làm mặc định để tiện test
        
        self.out_excel = "Bao_Cao_Tong_Hop_Hoan_Chinh.xlsx"
        self.out_word = "Bao_Cao_Tong_Hop_Hoan_Chinh.docx"

        self.setup_ui()

    def setup_ui(self):
        """Thiết lập giao diện người dùng"""
        # --- Phần chọn thư mục ---
        frame_top = tk.Frame(self.root, pady=15, padx=15)
        frame_top.pack(fill=tk.X)

        btn_select = tk.Button(frame_top, text="📂 Chọn thư mục nguồn", font=("Arial", 11), 
                               command=self.select_folder, width=20)
        btn_select.pack(side=tk.LEFT, padx=(0, 10))

        lbl_path = tk.Label(frame_top, textvariable=self.folder_path, font=("Arial", 10, "italic"), fg="gray")
        lbl_path.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # --- Phần chọn loại File muốn gộp ---
        frame_type = tk.Frame(self.root, pady=5, padx=15)
        frame_type.pack(fill=tk.X)
        
        lbl_type = tk.Label(frame_type, text="🎯 Chọn loại dữ liệu muốn gộp:", font=("Arial", 11, "bold"))
        lbl_type.pack(side=tk.LEFT, padx=(0, 10))
        
        cb_type = ttk.Combobox(frame_type, textvariable=self.file_type, 
                               values=["Excel (.xlsx)", "Word (.docx)"], 
                               state="readonly", font=("Arial", 11), width=15)
        cb_type.pack(side=tk.LEFT)

        # --- Phần nút thực thi ---
        frame_middle = tk.Frame(self.root, pady=15)
        frame_middle.pack(fill=tk.X)

        btn_merge = tk.Button(frame_middle, text="🚀 BẮT ĐẦU GỘP DỮ LIỆU", 
                              font=("Arial", 12, "bold"), bg="#4CAF50", fg="white", 
                              activebackground="#45a049", activeforeground="white",
                              command=self.process_files, height=2)
        btn_merge.pack(fill=tk.X, padx=50)

        # --- Phần hiển thị Log ---
        frame_bottom = tk.Frame(self.root, padx=15, pady=10)
        frame_bottom.pack(fill=tk.BOTH, expand=True)
        
        lbl_log = tk.Label(frame_bottom, text="Tiến trình thực hiện:", font=("Arial", 10, "bold"))
        lbl_log.pack(anchor=tk.W)

        self.txt_log = scrolledtext.ScrolledText(frame_bottom, height=15, font=("Consolas", 10), bg="#f4f4f4")
        self.txt_log.pack(fill=tk.BOTH, expand=True)
        self.txt_log.config(state=tk.DISABLED)

    def log(self, message):
        """In thông báo ra khung Log theo thời gian thực"""
        self.txt_log.config(state=tk.NORMAL)
        self.txt_log.insert(tk.END, message + "\n")
        self.txt_log.see(tk.END)
        self.txt_log.config(state=tk.DISABLED)
        self.root.update()

    def select_folder(self):
        selected_dir = filedialog.askdirectory(title="Chọn thư mục chứa các file cần gộp")
        if selected_dir:
            self.folder_path.set(selected_dir)
            self.txt_log.config(state=tk.NORMAL)
            self.txt_log.delete(1.0, tk.END)
            self.txt_log.config(state=tk.DISABLED)
            self.log(f"Đã chọn thư mục: {selected_dir}")

    def process_files(self):
        folder = self.folder_path.get()
        mode = self.file_type.get()
        
        if folder == "Chưa chọn thư mục nào..." or not folder:
            messagebox.showwarning("Cảnh báo", "Vui lòng chọn thư mục nguồn!")
            return

        self.log("="*50)
        self.log(f"BẮT ĐẦU QUÉT VÀ GỘP DỮ LIỆU {mode.upper()}...")
        
        try:
            if mode == "Excel (.xlsx)":
                self.merge_excel(folder)
            else:
                self.merge_word(folder)
        except PermissionError:
            self.log("❌ LỖI NGHIỆP VỤ: File tổng hợp đang bị mở. Vui lòng đóng file và thử lại.")
            messagebox.showerror("Lỗi hệ thống", "File đầu ra đang bị mở. Vui lòng đóng file và thử lại!")
        except Exception as e:
            self.log(f"❌ LỖI HỆ THỐNG: {str(e)}")
            messagebox.showerror("Lỗi", f"Đã xảy ra lỗi: {str(e)}")

    def merge_excel(self, folder):
        """Logic gộp Excel"""
        all_files = os.listdir(folder)
        excel_files = [f for f in all_files if f.endswith('.xlsx') and not f.startswith('~$') and f != self.out_excel]

        if not excel_files:
            self.log("❌ Lỗi: Không tìm thấy file Excel nào hợp lệ.")
            return

        self.log(f"Tìm thấy {len(excel_files)} file Excel.")
        dataframes = []

        for file in excel_files:
            file_path = os.path.join(folder, file)
            self.log(f"⏳ Đang đọc: {file}...")
            try:
                df = pd.read_excel(file_path, dtype=str)
                dataframes.append(df)
                self.log(f"   -> Thành công ({len(df)} dòng).")
            except Exception as e:
                self.log(f"   -> ❌ Lỗi: {str(e)}")

        if dataframes:
            self.log("⏳ Đang gộp dữ liệu...")
            merged_df = pd.concat(dataframes, ignore_index=True)
            output_path = os.path.join(folder, self.out_excel)
            merged_df.to_excel(output_path, index=False)
            self.log("✅ Đã xuất file Báo cáo Excel thành công!")
            messagebox.showinfo("Thành công", f"Gộp Excel hoàn tất!\nĐã tạo file: {self.out_excel}")

    def add_marker_to_doc(self, doc, filename):
        """Hàm phụ: Chèn dòng đánh dấu nguồn gốc lên đầu file Word"""
        if len(doc.paragraphs) > 0:
            p = doc.paragraphs[0].insert_paragraph_before()
        else:
            p = doc.add_paragraph()
            
        # Thêm text, in nghiêng để tạo cảm giác là ghi chú hệ thống
        run = p.add_run(f"[📌 Dữ liệu được trích xuất từ file: {filename}]")
        run.italic = True

    def merge_word(self, folder):
        """Logic gộp Word có đánh dấu nguồn gốc"""
        all_files = os.listdir(folder)
        word_files = [f for f in all_files if f.endswith('.docx') and not f.startswith('~$') and f != self.out_word]

        if not word_files:
            self.log("❌ Lỗi: Không tìm thấy file Word nào hợp lệ.")
            return

        self.log(f"Tìm thấy {len(word_files)} file Word.")
        
        # 1. Xử lý file gốc (Master Template)
        master_file = word_files[0]
        master_path = os.path.join(folder, master_file)
        self.log(f"⏳ Đang lấy [{master_file}] làm bản gốc...")
        
        try:
            master_doc = Document(master_path)
            self.add_marker_to_doc(master_doc, master_file) # Đánh dấu file đầu tiên
            composer = Composer(master_doc)
        except Exception as e:
            self.log(f"❌ Lỗi khi đọc bản gốc: {str(e)}")
            return

        # 2. Xử lý các file ghép thêm
        for file in word_files[1:]:
            doc_path = os.path.join(folder, file)
            self.log(f"⏳ Đang gộp: {file}...")
            try:
                doc = Document(doc_path)
                self.add_marker_to_doc(doc, file) # Đánh dấu file đang được ghép
                
                master_doc.add_page_break() 
                composer.append(doc)
                self.log(f"   -> Gộp thành công.")
            except Exception as e:
                self.log(f"   -> ❌ Lỗi: {str(e)}")

        # 3. Xuất file hoàn chỉnh
        output_path = os.path.join(folder, self.out_word)
        self.log("⏳ Đang xuất file Báo cáo Word...")
        composer.save(output_path)
        self.log("✅ Đã xuất file Báo cáo Word thành công!")
        messagebox.showinfo("Thành công", f"Gộp Word hoàn tất!\nĐã tạo file: {self.out_word}")

if __name__ == "__main__":
    root = tk.Tk()
    app = DocumentMergerApp(root)
    root.mainloop()