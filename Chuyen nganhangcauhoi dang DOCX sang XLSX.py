import docx
import pandas as pd
import re
import os

def extract_quiz_data(docx_file_path, excel_output_path="quiz_data_output.xlsx"):
    """
    Trích xuất dữ liệu câu hỏi, lựa chọn và đáp án từ file Word và lưu vào file Excel.
    """
    try:
        # 1. Đọc file Word
        doc = docx.Document(docx_file_path)
        full_text = []
        for para in doc.paragraphs:
            # Loại bỏ các ký tự đặc biệt như tab (\t)
            text = para.text.strip()
            if text:
                full_text.append(text)

        # Kết hợp các đoạn thành một chuỗi lớn để xử lý dễ hơn
        content = "\n".join(full_text)
        
        # 2. Phân tách các câu hỏi
        # Pattern tìm kiếm: "Câu [số]: [Nội dung câu hỏi]"
        # Dùng regex để tách nội dung thành từng câu hỏi
        # Các câu hỏi thường bắt đầu bằng "Câu [số]." hoặc "Câu [số]:"
        question_blocks = re.split(r'(?=\bCâu\s+\d+[\.:])', content)
        
        quiz_data = []
        
        # 3. Trích xuất thông tin cho từng khối câu hỏi
        for block in question_blocks:
            block = block.strip()
            if not block:
                continue

            question_data = {}
            
            # Tách Câu hỏi, Lựa chọn và Đáp án
            parts = re.split(r'\n(?=[A-D]\.)', block, maxsplit=1)
            
            # --- Trích xuất Câu hỏi ---
            if len(parts) > 0:
                # Câu hỏi là phần đầu tiên trước các lựa chọn A, B, C, D
                question_part = parts[0].strip()
                
                # Loại bỏ "Câu [số]." hoặc "Câu [số]:"
                question_match = re.search(r'^\bCâu\s+\d+[\.:]\s*(.*)', question_part, re.DOTALL)
                if question_match:
                    question_data['Câu hỏi'] = question_match.group(1).strip()
                else:
                    # Nếu không tìm thấy số câu, coi toàn bộ là câu hỏi và chuyển sang xử lý tiếp
                    question_data['Câu hỏi'] = question_part.strip()
            
            # --- Trích xuất Lựa chọn và Đáp án ---
            if len(parts) > 1:
                options_and_answer_part = parts[1].strip()
                
                # Tách các lựa chọn A, B, C, D
                options = re.findall(r'([A-D])\.\s*(.*?)(?=\n[B-D]\.|\nĐáp án:|$)', options_and_answer_part, re.DOTALL)
                
                # Khởi tạo 4 lựa chọn
                for i in range(1, 5):
                    question_data[f'Lựa chọn {i}'] = ""

                # Điền dữ liệu lựa chọn
                for label, text in options:
                    if label == 'A':
                        question_data['Lựa chọn 1'] = text.strip()
                    elif label == 'B':
                        question_data['Lựa chọn 2'] = text.strip()
                    elif label == 'C':
                        question_data['Lựa chọn 3'] = text.strip()
                    elif label == 'D':
                        question_data['Lựa chọn 4'] = text.strip()

                # Tách Đáp án đúng
                answer_match = re.search(r'Đáp án:\s*([A-D])\s*', options_and_answer_part)
                if answer_match:
                    question_data['Đáp án đúng'] = answer_match.group(1).strip()
                else:
                    question_data['Đáp án đúng'] = ""
            
            # Chỉ thêm vào danh sách nếu trích xuất được câu hỏi (tránh trường hợp khối trống)
            if 'Câu hỏi' in question_data and question_data['Câu hỏi']:
                quiz_data.append(question_data)

        # 4. Chuyển dữ liệu sang DataFrame và lưu vào Excel
        if quiz_data:
            df = pd.DataFrame(quiz_data)
            
            # Đảm bảo thứ tự cột theo yêu cầu
            column_order = [
                'Câu hỏi',
                'Lựa chọn 1',
                'Lựa chọn 2',
                'Lựa chọn 3',
                'Lựa chọn 4',
                'Đáp án đúng'
            ]
            
            # Chỉ giữ lại các cột đã trích xuất được
            final_columns = [col for col in column_order if col in df.columns]
            df = df[final_columns]
            
            df.to_excel(excel_output_path, index=False)
            
            print(f"✅ Đã trích xuất thành công {len(df)} câu hỏi và lưu vào file: {excel_output_path}")
            return True
        else:
            print("❌ Không tìm thấy dữ liệu câu hỏi hợp lệ nào trong file Word.")
            return False

    except FileNotFoundError:
        print(f"❌ Lỗi: Không tìm thấy file tại đường dẫn: {docx_file_path}")
        return False
    except Exception as e:
        print(f"❌ Đã xảy ra lỗi trong quá trình xử lý: {e}")
        return False

# --- THAY ĐỔI ĐƯỜNG DẪN FILE CỦA BẠN TẠI ĐÂY ---
# Đảm bảo file Word và script Python nằm cùng thư mục hoặc cung cấp đường dẫn đầy đủ
docx_file = "Ngan_hang_cau_hoi_Form.docx"

# Tên file Excel đầu ra
output_excel_file = "quiz_data_output_.xlsx"

# Chạy hàm trích xuất
extract_quiz_data(docx_file, output_excel_file)
