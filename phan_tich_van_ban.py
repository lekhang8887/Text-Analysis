import csv #đọc file csv
import re # thư viện dùng để lọc từ
import random #hàm ngẫu nhiên
import datetime #hàm lấy thời gian
import os # thư viện giao tiếp với hệ thống
import chardet # thư viện dùng để đoán encoding(bảng mã)
import math
from collections import Counter

import numpy as np #hàm tính mảng (array)

from docx import Document # thư viện đọc file word
from pypdf import PdfReader # thư viện đọc file pdf

import sys # Tương tác trực tiếp với trình thông dịch Python
from PyQt5.QtWidgets import  (QApplication, QMainWindow, QWidget, QVBoxLayout, 
                              QHBoxLayout,QPushButton, QLabel ,QTextEdit, QLineEdit, QTextBrowser ,QSpinBox ,QTableWidget ,QHeaderView,
                              QFileDialog ,QMessageBox ,QTableWidgetItem,QDialog) #các nút bấm ,nhãn ,bảng ,ô nhập liệu ,....
from PyQt5.QtCore import Qt # canh lề
import matplotlib.pyplot as plt # thư viện tạo biểu đồ

# lớp phân tích văn bản
class TextAnalyzer:
    # tạo hàm khỏi tạo các giá trị , self là đối tượng được chỉ định ,content="" là đặt tham số mặc định
    def __init__(self ,content="" , use_lk = True ):
        self.content = content
        self.use_lk = use_lk
        self.word_list = self.cleaning_file(content) # gọi hàm bên dưới
        self.r_predict_language = self.predict_language_reading_time(content) # gọi hàm bên dưới

    # Hàm làm sạch dữ liệu 
    def cleaning_file(self ,text):
        down_text = text.lower() # lấy toàn bộ nội dung của văn bản và đưa về kiểu viết thường

        # "r" là rawdata (dữ liệu thô) , [...] là gặp các từ a-z A-Z các kí tự tiếng việt thì quét nếu nằm
        # ngoài cái này thì bỏ qua , "+" tức là lấy các kí tự liền kề nếu chúng có nhiều hơn 2 kí tự
        sample_word = r'[a-zàáảãạâầấẩẫậăằắẳẵặèéẻẽẹêềếểễệđìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ]+'
        # re.findall(sample_word, down_text): lấy ĐK của hàm sample_word và quét trong toàn bộ down_text
        # down_text là đang lưu nội dụng của văn bản được mở lên hoặc viết trực tiếp trên khung khi ta bấm nút phân tích
        found_words = re.findall(sample_word, down_text)

        # lọc từ với đk để tránh các từ bị vô nghĩa
        self.all_valid_word = [word for word in found_words 
        if len(word) >= 2 or word in ['ý', 'ở', 'ổ', 'y', 'ủ', 'u', 'ú', 'ỉ', 'ả', 'a', 'à',
                                       'á', 'ạ', 'ô', 'ồ', 'ố', 'ơ', 'ờ', 'ỡ', 'ợ', 'ù'] 
        ]
        # danh sách động từ nối
        if self.use_lk:
            try:
                list_lf = [] #tạo danh sách rỗng
                with open("linking_verb.txt", "r" ,encoding="utf-8") as file: #đọc tệp
                    for word in file: #đọc từng dòng của tệp linking_verb.txt
                        list_lf.append(word.strip()) #lưu vào list_lf , loại bỏ các kí tự khoảng trắng đầu,cuối 
                self.linking_verb = list_lf #gán biến
                # hàm set() dùng để lọc kí tự nhanh hơn , giống như tìm kiếm theo kí tự đầu trong zalo 
                # lấy tựng kí tự trong all_valid_word với đk nếu từ không nằm trong linking_verb thì nhận và lưu list vào nlk_valid_word
                linking_verb = set(self.linking_verb)
                nlk_valid_word = [word for word in self.all_valid_word if word not in linking_verb]

                return nlk_valid_word # trả về giá trị này cho hàm này
            except Exception:
                return 

        else:
            return self.all_valid_word

    # hàm dự đoán ngôn ngữ văn bản 
    def predict_language_reading_time(self ,text):
        down_text = text.lower()

        try:
            len_all_valid_word = len(self.all_valid_word) # độ dài của toàn bộ từ có trong văn bản

            sample_word_en = r'\b[a-z]+\b'  # lọc từ tiếng anh , \b..\b tức là xem từ đầu - cuối của cả kí chữ đó , không cắt xẻ lung tung
            found_words_en = re.findall(sample_word_en, down_text)
            valid_word_en = [word for word in found_words_en if len(word) >=2 or word in ["a" ,"i"]]

            result_en = len(valid_word_en) # tính độ dài các từ hợp lệ đã đc trích xuất

            reading_time = len_all_valid_word / 180 #tính thời gian đọc

            presentation_time = len_all_valid_word / 100 #tính thời gian thuyết trình

            report_time = (f"| thời gian đọc: {round(reading_time,2)} phút | thời gian thuyết trình: {round(presentation_time,2)} phút")

            if result_en / len_all_valid_word *100 < 50 :
                return f"Tiếng Việt , độ tin cậy: {100-result_en/len_all_valid_word*100:.2f}% {report_time}"
            elif result_en / len_all_valid_word *100 > 50:
                return f"Tiếng Anh , độ tin cậy: {result_en/len_all_valid_word*100:.2f}% {report_time}"
            else:
                return f"Văn bản này được dự đoán viết bằng cả tiếng Anh và tiếng Việt, tỉ lệ 50% - 50% {report_time}"
        except Exception as e:
            return f"lỗi , không dự đoán được ngôn ngữ do: {e}"
    
    # Hàm phân tích tệp
    def statistic_file(self):
        # nếu self.word_list rỗng trả về None
        if not self.word_list:
            return None
        # lọc từng kí tự trong self.word_list và tính độ dài của từ đó và lưu list vào array
        array = np.array([len(word) for word in self.word_list])
        #lọc ra các chữ có độ dài lớn nhất
        word_max = set([word for word in self.word_list if len(word) == int(np.max(array))])
        #lọc ra các chữ có độ dài nhỏ nhất
        word_min = set([word for word in self.word_list if len(word) == int(np.min(array))])
        # Hàm np.unique() trả về hai giá trị là : từ độc nhất và số lượng từ đó xuất hiện trong danh sách (return_counts=True)
        list_unique , counts_replace = np.unique(self.word_list ,return_counts=True)
        # np.argsort() hàm này dùng để sắp xếp thứ tự từ cao đến thấp 
        # -counts_replace: phải thêm đối số này vì hàm mặc định sắp xếp theo thứ tự thấp đến cao
        sort = np.argsort(-counts_replace)
        # lấy giá trị theo sort (lấy từ cao đến thấp của sort_word ,sort_num)
        sort_word = list_unique[sort]
        sort_num = counts_replace[sort]
        # hàm zip() để lấy cacs giá trị thành dạng tuple với tuple lưu hai giá trị theo dạng (sort_word, sort_num)
        # lọc giá trị của từng giá trị trong tulpe với đk num > 3 và lưu list này theo tulpe vào top_words
        top_words = [(word ,num) for word, num in zip(sort_word, sort_num) if num > 3
                    ][::]
        # lọc tất cả giá trị của từng giá trị trong tulpe và lưu list này theo tulpe vào all_top_words
        all_top_words = [(word ,num) for word, num in zip(sort_word, sort_num)][::]
        # trả về giá trị theo dạng dict (từ điển => {key:value})
        return {
            "all_total" : self.word_list, # danh sách toàn bộ từ trong văn bản đã đc lọc qua 
            "len_total_words": len(array), #độ dài của toàn bộ từ trong văn bản
            "len_unique_words": len(list_unique), #độ dài của tất cả từ độc nhất
            "avg_length": round(float(np.mean(array)), 2), #trung bình độ dài
            "median_length": round(float(np.median(array)), 2), #trung vị 
            "max_length": int(np.max(array)), #dài nhất
            "word_max": word_max, # chữ dài nhất
            "min_length": int(np.min(array)), #nhỏ nhất
            "word_min": word_min, #các chữ nhỏ nhất
            "top_words": top_words, # trả về tất cả các tuple với đk num > 3 (hay số lần lặp > 3)
            "all_top_words":all_top_words, # trả về tất cả các tuple (lấy từ đầu đến cuối)
            "list_unique" : list_unique, # danh sách tất cả từ độc nhất
            "all_valid_word":self.all_valid_word} # danh sách tất cả từ trong văn bản (chưa loại bỏ các từ trong biến linking_verb)
    
    @staticmethod # phương thức trang trí: tức là tạo nên một hàm có liên quan logic với class cha  
                  # nhưng không cần tham số self vì hàm này độc lập (hay gọi là hàm phụ)
    # Hàm đánh giá
    def evaluate(result):
        #tính ttr ,total_complexity lấy các giá trị dựa theo các key của dict (từ điển)
        ttr = len(result["list_unique"]) / result["len_total_words"] *100 #độ phong phú của văn bản
        text_complexity = sum([len(word) for word in result["list_unique"] if len(word) >= 5]) #độ phức tạp của văn vản
        total_complexity = text_complexity / result["len_total_words"] *100
        
        if ttr >= 55:
            ttr_eval = "🟢 Vốn từ vựng phong phú và các cách diễn đạt đa dạng"
        elif 45 <= ttr < 55:
            ttr_eval = "🟡 Từ vựng đạt chuẩn, cách diễn đạt khá trôi chảy"
        else:
            ttr_eval = "🔴 Vốn từ vựng hạn chế, thường xuyên lặp lại từ ngữ"

        if total_complexity > 55:
            tcpl_eval = "🟢 Văn bản phức tạp, tài liệu học thuật chuyên sâu"
        elif 46 <= total_complexity <= 55:
            tcpl_eval = "🟡 Văn bản nâng cao, nội dung văn bản ở mức độ cao"
        elif 35 <= total_complexity <= 45:
            tcpl_eval = "🟠 Văn bản tiêu chuẩn, thông thường"
        else:
            tcpl_eval = "🔴 Văn bản đơn giản, phổ biến"
        # lọc điều kiện để tránh sai sót trong tính toán nếu trổng từ < 500
        if result["len_total_words"] < 500:
            evaluation_report = (f"❗ Tổng từ ít hơn 500 từ nên các tính toán có thể xảy ra sai sót\n"
                                 f"❗ Chúng tôi khuyên bạn nên mở tệp hoặc viết trực tiếp văn bản từ 500 từ trở lên. trân trọng!\n"
                                 f"Chú giải biểu tượng: 🟢 xuất sắc, 🟡 tốt, 🟠 đạt yêu cầu, 🔴 không đạt yêu cầu \n"
                                 f"TTR:{round(ttr,2)} => {ttr_eval}\n"
                                 f"TCPL: {round(total_complexity,2)} => {tcpl_eval}")
            return evaluation_report
        # nếu đk ngược lại dùng cái này
        else:
            evaluation_report = (f"Chú giải biểu tượng: 🟢 xuất sắc, 🟡 tốt, 🟠 đạt yêu cầu, 🔴 không đạt yêu cầu \n"
                                    f"TTR:{round(ttr,2)} => {ttr_eval}\n"
                                    f"TCPL: {round(total_complexity,2)} => {tcpl_eval}")
            return evaluation_report
    @staticmethod
    def compare_texts(text_a, text_b, n=3): # n=3 nghĩa là mặc định so sánh cụm 3 từ liên tiếp giống nhau
        analyzer_a = TextAnalyzer(text_a)
        analyzer_b = TextAnalyzer(text_b)
        if not analyzer_a.word_list or not analyzer_b.word_list:
            return None

        count_a = Counter(analyzer_a.word_list)
        count_b = Counter(analyzer_b.word_list)
        set_a, set_b = set(count_a), set(count_b)
        common = set_a & set_b
        union = set_a | set_b

        # 1. Jaccard: tỉ lệ từ chung trên tổng từ độc nhất của cả hai (chỉ xét có/không, bỏ qua tần suất)
        jaccard = len(common) / len(union) * 100
        # 2. Overlap: từ chung so với văn bản có ít từ độc nhất hơn (phát hiện văn bản ngắn nằm trong văn bản dài)
        overlap = len(common) / min(len(set_a), len(set_b)) * 100
        # 3. Cosine: so sánh có tính tần suất, coi mỗi văn bản là một vector từ
        dot = sum(count_a[w] * count_b[w] for w in common)
        norm_a = math.sqrt(sum(c * c for c in count_a.values()))
        norm_b = math.sqrt(sum(c * c for c in count_b.values()))
        cosine = dot / (norm_a * norm_b) * 100

        # 4. Cụm n từ liên tiếp trùng nhau (dùng valid_word - chưa bỏ từ nối - để giữ đúng câu chữ gốc)
        def get_ngrams(words):
            return {tuple(words[i:i + n]) for i in range(len(words) - n + 1)}
        grams_a = get_ngrams(analyzer_a.all_valid_word)
        grams_b = get_ngrams(analyzer_b.all_valid_word)
        common_grams = grams_a & grams_b
        if grams_a and grams_b:
            phrase_ratio = len(common_grams) / min(len(grams_a), len(grams_b)) * 100
        else:
            phrase_ratio = 0.0

        # danh sách từ chung: (từ, số lần ở A, số lần ở B), xếp theo mức độ xuất hiện chung nhiều nhất
        common_words = sorted(
            [(w, count_a[w], count_b[w]) for w in common],
            key=lambda x: (-min(x[1], x[2]), -(x[1] + x[2]), x[0]))

        # ví dụ vài cụm trùng nhau để người dùng dễ hình dung
        examples = sorted(" ".join(g) for g in common_grams)[:10]

        return {
            "total_a": len(analyzer_a.word_list),
            "total_b": len(analyzer_b.word_list),
            "unique_a": len(set_a),
            "unique_b": len(set_b),
            "common_count": len(common),
            "jaccard": round(jaccard, 2),
            "overlap": round(overlap, 2),
            "cosine": round(cosine, 2),
            "phrase_ratio": round(phrase_ratio, 2),
            "n": n,
            "common_words": common_words,
            "common_phrases": examples,
            "common_phrases_count": len(common_grams),
        }
    
    def evaluate_compare(cmp):
        if cmp["phrase_ratio"] >= 30 or cmp["cosine"] >= 85:
            level = "🔴 Hai văn bản rất giống nhau, có dấu hiệu trùng lặp / sao chép nội dung"
        elif cmp["cosine"] >= 60:
            level = "🟠 Hai văn bản có nhiều điểm tương đồng (nhiều khả năng cùng chủ đề, cùng cách diễn đạt)"
        elif cmp["cosine"] >= 30:
            level = "🟡 Hai văn bản có một số điểm tương đồng nhất định"
        else:
            level = "🟢 Hai văn bản ít điểm tương đồng"

        report = (f"{level}\n"
                  f"Cosine: {cmp['cosine']}% | Jaccard: {cmp['jaccard']}% | Overlap: {cmp['overlap']}% | "
                  f"Cụm {cmp['n']} từ trùng: {cmp['phrase_ratio']}% ({cmp['common_phrases_count']} cụm)")
        if cmp["common_phrases"]:
            report += "\nVí dụ cụm trùng: " + " | ".join(cmp["common_phrases"][:5])
        if min(cmp["total_a"], cmp["total_b"]) < 500:
            report += "\n❗ Có văn bản dưới 500 từ nên kết quả chỉ mang tính tham khảo"
        return report

# lớp quản lí tệp
class FileManager:
    @staticmethod
    def read_file(link):
        # hàm os.path.splitext(link)[1].lower() là lấy trong tham số link (hàm này trả về hai giá trị)
        # [0] là lấy đường dẫn tuyệt đối của tệp
        # [1] là lấy tên đuôi tệp
        ext = os.path.splitext(link)[1].lower()

        if ext == ".docx":
            try:
                # Document(link) đọc tệp .docx và lưu vào biến read
                read = Document(link)
                # lọc qua từng đoạn với đk là xóa bỏ các khoảng trắng dư ở đầu và đuôi của đoạn đó (làm sạch dữ liệu)
                paragraphs = [p.text for p in read.paragraphs if p.text.strip()]
                # hàm .join(paragraphs) dùng để nối các đoạn văn đã lọc và cách nhau bằng dấu xuống dòng 
                return '\n'.join(paragraphs)
            # Exception là trả về bất kì lỗi nào và đc đặt biệt danh là e
            except Exception as e:
                raise Exception(f"Không thể đọc tệp Word (.docx): {e}")

        elif ext == '.pdf':
            try:
                # PdfReader(link) đọc tệp .pdf và lưu vào biến read
                read = PdfReader(link)
                # lọc qua từng trang của tệp pdf và trả về các chữ trong trang đó 
                # nếu tệp không có kiểu chữ (str) thì trả về một chuỗi rỗng
                pages = [page.extract_text() or "" for page in read.pages]
                # nối văn bản lại
                return '\n'.join(pages)
            except Exception as e:
                raise Exception(f"Không thể đọc tệp PDF (.pdf): {e}")

        elif ext == ".txt":
            try:
                # mở tệp và đọc bằng mã nhị phân vì nếu không đọc bằng mã nhị phân thì các kí tự có dấu sẽ bị lỗi font
                with open(link ,"rb") as f: #rb: mã nhị phân
                    raw_data = f.read()
                # hàm chardet.detect(raw_data) dùng để đưa ra dự đoán về encoding
                Code_table_results = chardet.detect(raw_data)
                # nếu không dự đoán được encoding thì thay bằng encoding utf-8
                guessing_code_table = Code_table_results['encoding'] or 'utf-8'

                # mở file với quyền đọc , lấy encoding = guessing_code_table 
                # errors='ignore' là bỏ qua các lỗi không đọc được để không báo lỗi
                with open(link, 'r', encoding=guessing_code_table, errors='ignore') as f:
                    return f.read() # trả về toàn bộ nội dung tệp đã đọc
            except Exception as e:
                raise Exception(f"Không thể đọc tệp TXT (.txt): {e}")
        else:
            raise Exception("Định dạng tệp không được hỗ trợ! Chỉ chấp nhận các tệp .txt, .docx và .pdf")
            
        
    @staticmethod
    # Hàm xuất tệp .csv
    def export_report_csv(link , result_statistic ,result_index):
        # tạo mã báo cáo ngẫu nhiên
        report_code = f"REP-{random.randint(1000,99999)}"
        # tạo mã thời gian lấy bằng thòi gian máy tính ngay lúc đó , và định dạng ngày-tháng-năm  giờ-phút-giây-(AM/PM)
        create_time = datetime.datetime.now().strftime("%d-%m-%y  %H:%M:%S %p")

        # mở tệp với quyền viết , encoding='utf-8-sig' ,newline="" tránh tạo ra hai khoảng trống (\n\n)
        with open(link, mode='w', encoding='utf-8-sig', newline="") as f:
            write_file = csv.writer(f) #viết tệp
            #tạo các giá trị để viết vào tệp 
            write_file.writerow(["Mã báo cáo", report_code])
            write_file.writerow(["Mã thời gian", create_time])
            write_file.writerow([])

            write_file.writerow(["CHỈ SỐ THỐNG KÊ", "GIÁ TRỊ"])
            write_file.writerow(["Tổng từ", result_statistic["len_total_words"]])
            write_file.writerow(["Tổng từ độc nhất", result_statistic["len_unique_words"]])
            write_file.writerow(["Độ dài từ trung bình (mean)", result_statistic["avg_length"]])
            write_file.writerow(["Độ dài từ trung vị (Median)", result_statistic["median_length"]])
            write_file.writerow(["Độ dài từ tối đa (Max)", result_statistic["max_length"]])
            write_file.writerow(["các từ dài nhất", ", ".join(result_statistic["word_max"])])
            write_file.writerow(["Độ dài từ tối thiểu (Min)", result_statistic["min_length"]])
            write_file.writerow(["các từ nhỏ nhất ", ", ".join(result_statistic["word_min"])])
            write_file.writerow([])

            write_file.writerow(["Báo cáo đánh giá" , TextAnalyzer.evaluate(result_statistic)])
            write_file.writerow([])

            if result_index > 0:
                write_file.writerow(["Các từ hoàn chỉnh xuất hiện thường xuyên nhất", "Tần suất"])
                #lấy từng cặp giá trị trong tuple để viết vào tệp ,có giới hạn số tuple 
                for word, num in result_statistic["top_words"][:result_index]:
                    write_file.writerow([word, num])

            else:
                write_file.writerow(["Các từ hoàn chỉnh xuất hiện thường xuyên nhất", "Tần suất"])
                #lấy từng cặp giá trị trong tuple để viết vào tệp
                for word, num in result_statistic["top_words"]:
                    write_file.writerow([word, num])

class CompareWindow(QDialog): # lớp con của QDialog để tạo ra một cửa sổ so sánh hai văn bản
    def __init__(self, parent=None, initial_text=""):
        super().__init__(parent)
        self.setWindowTitle("So sánh điểm tương đồng giữa hai văn bản")
        self.resize(1100, 760)
        self.setStyleSheet("""
            QDialog { background-color: #F3F6FC; }
            QWidget { font-family: "Segoe UI"; font-size: 10pt; color: #24324A; }
            QLabel { color: #1E3A8A; font-weight: 700; }
            QPushButton {
                background-color: #2563EB; color: white; border: none;
                border-radius: 8px; padding: 9px 14px; font-weight: 600;
            }
            QPushButton:hover { background-color: #1D4ED8; }
            QTextEdit {
                background: white; border: 1px solid #CBD5E1;
                border-radius: 8px; padding: 8px;
            }
            QTableWidget {
                background: white; alternate-background-color: #F3F7FD;
                border: 1px solid #D5DEEC; gridline-color: #E5EAF2;
            }
            QHeaderView::section {
                background: #E8EFFB; color: #1E3A8A; padding: 8px;
                border: none; font-weight: 700;
            }
        """)

        self.label_a = QLabel("📄 Văn bản A:")
        self.label_b = QLabel("📄 Văn bản B:")
        self.text_a = QTextEdit()
        self.text_b = QTextEdit()
        self.text_a.setPlaceholderText("💥 Mở tệp hoặc dán / viết văn bản A tại đây...")
        self.text_b.setPlaceholderText("💥 Mở tệp hoặc dán / viết văn bản B tại đây...")
        if initial_text: # nếu cửa sổ chính đang có văn bản thì đưa sang ô A luôn cho tiện
            self.text_a.setPlainText(initial_text)

        self.button_open_a = QPushButton("📂 Mở tệp cho văn bản A")
        self.button_open_b = QPushButton("📂 Mở tệp cho văn bản B")
        self.button_compare = QPushButton("⚡ So sánh hai văn bản")

        self.label_summary = QLabel("📊 Chưa có dữ liệu so sánh")
        self.text_eval = QTextEdit()
        self.text_eval.setReadOnly(True) # chỉ cho đọc
        self.text_eval.setMaximumHeight(120)
        self.text_eval.setPlaceholderText("💥 Nhận xét sẽ xuất hiện tại đây...")

        self.table = QTableWidget()
        self.table.setColumnCount(3)
        self.table.setHorizontalHeaderLabels(["Từ chung", "Số lần ở văn bản A", "Số lần ở văn bản B"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setEditTriggers(QTableWidget.NoEditTriggers) # không cho sửa ô trong bảng
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setDefaultSectionSize(34)

        # bố cục: 2 cột (A | B) ở trên, kết quả ở dưới
        col_a = QVBoxLayout()
        col_a.addWidget(self.label_a)
        col_a.addWidget(self.button_open_a)
        col_a.addWidget(self.text_a)
        col_b = QVBoxLayout()
        col_b.addWidget(self.label_b)
        col_b.addWidget(self.button_open_b)
        col_b.addWidget(self.text_b)
        top = QHBoxLayout()
        top.addLayout(col_a, 1)
        top.addLayout(col_b, 1)

        main = QVBoxLayout()
        main.addLayout(top, 3)
        main.addWidget(self.button_compare)
        main.addWidget(self.label_summary)
        main.addWidget(self.text_eval)
        main.addWidget(QLabel("📈 Các từ xuất hiện ở cả hai văn bản:"))
        main.addWidget(self.table, 2)
        self.setLayout(main)

        # "checked=False" để lambda nhận được tham số mà tín hiệu clicked truyền vào
        self.button_open_a.clicked.connect(lambda checked=False: self.open_into(self.text_a))
        self.button_open_b.clicked.connect(lambda checked=False: self.open_into(self.text_b))
        self.button_compare.clicked.connect(self.compare)

    # hàm mở tệp và đưa nội dung vào khung được chỉ định
    def open_into(self, target):
        link, _ = QFileDialog.getOpenFileName(
            self, "Select Document File", "",
            "Valid Files (*.txt *.docx *.pdf);;Text File (*.txt);;Word Document (*.docx);;PDF Document (*.pdf)")
        if link:
            try:
                target.setPlainText(FileManager.read_file(link))
            except Exception as e:
                QMessageBox.critical(self, "Lỗi đọc tệp", str(e))

    # hàm so sánh
    def compare(self):
        content_a = self.text_a.toPlainText().strip()
        content_b = self.text_b.toPlainText().strip()
        if not content_a or not content_b:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng nhập hoặc mở đủ cả hai văn bản trước!")
            return

        cmp = TextAnalyzer.compare_texts(content_a, content_b)
        if not cmp:
            QMessageBox.warning(self, "Thông báo", "Không trích xuất được từ hợp lệ nào ở một trong hai văn bản!")
            return

        self.label_summary.setText(
            f"📊 Từ độc nhất A: {cmp['unique_a']} | B: {cmp['unique_b']} | "
            f"Từ chung: {cmp['common_count']} | Cosine: {cmp['cosine']}% | Jaccard: {cmp['jaccard']}%")
        self.text_eval.setText(TextAnalyzer.evaluate_compare(cmp))

        rows = cmp["common_words"]
        self.table.setRowCount(len(rows))
        for row, (word, num_a, num_b) in enumerate(rows):
            self.table.setItem(row, 0, QTableWidgetItem(str(word)))
            self.table.setItem(row, 1, QTableWidgetItem(str(num_a)))
            self.table.setItem(row, 2, QTableWidgetItem(str(num_b)))
# lớp của sổ chính(có lớp cha là QMainWindow)
class MainWindow(QMainWindow):
    # hàm khởi tạo của lớp MainWindow
    def __init__(self):
        super().__init__() # hàm khởi tạo của QMainWindow ,ta dùng hàm super() để lấy toàn bộ hàm khởi tạo
                           # cái mà đã đc khởi tạo sẵn trong lớp QMainWindow
        self.setWindowTitle("Phân tích văn bản")
        self.use_lk = True # khai báo giá trị ban đầu cho biến 
        self.result = None # khai báo giá trị ban đầu cho biến


        self.button_open = QPushButton("📂 Mở tệp (.docx, .pdf, .txt)" ) #tạo nút bấm
        self.button_analysis = QPushButton("⚡ Phân tích văn bản" )
        self.button_export = QPushButton("💾 Xuất tệp báo cáo" )
        self.button_statistical_table = QPushButton("🚩 Xuất hình ảnh thống kê")
        self.button_search = QPushButton("🛠 Tra cứu từ")
        self.button_o_f_lk = QPushButton("Chế độ đang lọc các từ nối")
        self.button_compare = QPushButton("So sánh 2 văn bản")

        self.spin_table = QSpinBox() # tạo ra cái bảng có tăng/giảm giá trị
        self.spin_chart = QSpinBox()

        self.label_config = QLabel("🔺🔻 Tùy chỉnh số lượng từ hiển thị trên bảng (Min:0 <-> Max:10000) | trên biểu đồ (Min:10 <-> Max:60)")
        self.label_search = QLabel("✨ Bảng tra cứu từ hoặc cụm từ:") #tạo nhãn dán 
        self.label_f_p_lg = QLabel("🌠 Chế độ lọc <<<---->>> 🌟 Dự đoán ngôn ngữ")
        self.label_textedit = QLabel("📲🔻 Nội dung văn bản được trích xuất:")
        self.label_evaluate = QLabel("💯🔻 Đánh giá cách diễn đạt trong văn bản:")
        self.label_data = QLabel("📊 Chỉ số: Không có dữ liệu")
        self.label_statistics = QLabel("📈 Bảng thống kê số lần xuất hiện của các từ:")
        self.text_frame = QTextEdit() #tạo khung có thể nhập liệu được
        self.text_frame_search = QLineEdit() # tạo khung cho phép nhập chỉ 1 dòng
        self.text_evaluate = QTextBrowser() # tạo một khung nhưng không cho phép ta viết trực tiếp lên (chỉ đọc thôi)
        self.text_predict_language = QTextBrowser()
        self.table = QTableWidget() #tạo bảng có hàng và cột
        self.UI() # gọi hàm bên dưới

    def UI(self):
        central_widget = QWidget() #tạo lớp lót trung tâm ,nếu không có thì các thuộc tính sẽ không hiển thị
        self.setCentralWidget(central_widget)

        hbox_main = QHBoxLayout() #hàm sắp xếp các thuộc tính theo hàng ngang
        hbox_main.setSpacing(10)
        hbox_main.setAlignment(Qt.AlignCenter)   #thiết lập vị trí 
        hbox_main.addWidget(self.button_open ,1) #thêm các thuộc tính vào lớp lót ,"1" là tỉ lệ co giản ,càng lớn chiếm cành nhiều
        hbox_main.addWidget(self.button_analysis ,1)
        hbox_main.addWidget(self.button_export ,1)
        hbox_main.addWidget(self.button_statistical_table,1)
        hbox_main.addWidget(self.button_compare, 1)
        self.button_export.setEnabled(False) #ẩn nút bấm 
        self.button_statistical_table.setEnabled(False)

        vbox_main = QVBoxLayout() #hàm sắp xếp các thuộc tính theo chiều dọc
        vbox_main.setContentsMargins(18, 16, 18, 16)
        vbox_main.setSpacing(10)
        vbox_main.setAlignment(Qt.AlignTop)  
        vbox_main.addLayout(hbox_main) #Hàm thêm thuộc tính sắp xếp

        config_layout = QHBoxLayout()
        config_layout.setSpacing(10)
        vbox_main.addWidget(self.label_config)
        vbox_main.addLayout(config_layout)
        config_layout.setAlignment(Qt.AlignLeft)
        config_layout.addWidget(self.spin_table)
        config_layout.addWidget(self.spin_chart)

        self.spin_table.setRange(0,10000) #giới hạn giá trị
        self.spin_table.setValue(0) #giá trị mặc định
        self.spin_table.setSpecialValueText(" Hiển thị tất cả từ lặp từ 4 lần trở lên trên bảng ") #hiển thị ở chữ khi giá trị là thấp nhất
        self.spin_table.setSuffix(" từ sẽ được hiển thị trên bảng thống kê") #hiển thị chữ phía sau khi giá trị tăng/giảm
        self.spin_table.setMinimumWidth(360)
        self.spin_table.setMaximumWidth(430)
        self.spin_table.setMinimumHeight(38)

        self.spin_chart.setRange(10,60)
        self.spin_chart.setValue(10)
        self.spin_chart.setSpecialValueText(" hiển thị 10 từ trên bảng biểu đồ ")
        self.spin_chart.setSuffix(" từ sẽ được hiển thị trên bảng biểu đồ")
        self.spin_chart.setMinimumWidth(360)
        self.spin_chart.setMaximumWidth(430)
        self.spin_chart.setMinimumHeight(38)

        f_p_lg_layout = QHBoxLayout()
        f_p_lg_layout.setSpacing(10)
        vbox_main.addWidget(self.label_f_p_lg)
        vbox_main.addLayout(f_p_lg_layout)
        f_p_lg_layout.addWidget(self.button_o_f_lk, 1)
        f_p_lg_layout.addWidget(self.text_predict_language, 4)

        # Ô dự đoán ngôn ngữ chỉ hiển thị một dòng:
        # tắt thanh cuộn để tránh chiếm diện tích và gây cảm giác chữ bị cắt.
        self.text_predict_language.setObjectName("language_prediction")
        self.text_predict_language.setMinimumHeight(44)
        self.text_predict_language.setMaximumHeight(48)
        self.text_predict_language.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.text_predict_language.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.text_predict_language.setLineWrapMode(QTextEdit.NoWrap)
        self.text_predict_language.document().setDocumentMargin(0)
        self.text_predict_language.setPlaceholderText(
            "🔥 Dự đoán ngôn ngữ của văn bản sẽ xuất hiện tại đây..."
        )


        search_layout = QHBoxLayout() 
        search_layout.setSpacing(10)
        vbox_main.addWidget(self.label_search) 
        vbox_main.addLayout(search_layout)
        search_layout.addWidget(self.text_frame_search,3) 
        search_layout.addWidget(self.button_search,1) 
        #hàm setPlaceholderText() dùng để ghi chữ chìm
        self.text_frame_search.setPlaceholderText("💥 Vui lòng nhập từ hoặc cụm từ (❗ không dấu câu) cần tra cứu vào đây!") 
        self.button_search.setEnabled(False) 

        self.text_frame_search.setMinimumHeight(35)
        self.text_frame_search.setMaximumHeight(42) #hàm thiết lập độ cao tối đa
        
        vbox_main.addWidget(self.label_textedit)

        #hàm setPlaceholderText() dùng để ghi chữ chìm
        self.text_frame.setPlaceholderText("💥 Nội dung được trích xuất từ tệp (.docx, .pdf, .txt) sẽ xuất hiện tại đây...")
        vbox_main.addWidget(self.text_frame )

        vbox_main.addWidget(self.label_evaluate)

        self.text_evaluate.setPlaceholderText("🌏 Nội dung đánh giá sẽ xuất hiện tại đây...")
        self.text_evaluate.setMinimumHeight(105)
        self.text_evaluate.setMaximumHeight(145)
        vbox_main.addWidget(self.text_evaluate)

        vbox_main.addWidget(self.label_data)

        vbox_main.addWidget( self.label_statistics)

        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setDefaultSectionSize(34)
        self.table.setColumnCount(2) #hàm tạo cột
        self.table.setHorizontalHeaderLabels(["Từ vựng hoàn chỉnh", "Số lần lặp lại"]) #thiết lập tiêu đề cho mỗi cột
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch) #thiết lặp độ co giãn tự động

        vbox_main.addWidget(self.table)

        central_widget.setLayout(vbox_main) # đặt layout cho toàn widget theo chiều dọc

        # đặt biệt danh cho đối tượng ( hay gọi là 'id' trong html/CSS )
        self.button_open.setObjectName("open")
        self.button_analysis.setObjectName("analysis")
        self.button_export.setObjectName("export")
        self.button_statistical_table.setObjectName("statistical_table")
        self.button_search.setObjectName("search") 
        self.button_o_f_lk.setObjectName("o_f_lk")
        self.button_compare.setObjectName("compare")
        self.label_f_p_lg.setObjectName("label_f_p_lg")
        self.label_textedit.setObjectName("label_textedit")
        self.label_search.setObjectName("label_search") 
        self.label_evaluate.setObjectName("label_evaluate")
        self.label_data.setObjectName("label_data")
        self.label_statistics.setObjectName("label_statistics")

        # hàm dùng để gọi hàm khi ta nhấn nút
        self.button_open.clicked.connect(self.open_file)
        self.button_analysis.clicked.connect(self.analysis_file)
        self.button_export.clicked.connect(self.export_file)
        self.button_statistical_table.clicked.connect(self.export_statistical_table)
        self.button_search.clicked.connect(self.search_word)
        self.text_frame_search.returnPressed.connect(self.search_word) # nhấn enter là có thể tra từ mà không cần nhấn nút
        self.button_o_f_lk.clicked.connect(self.o_f_lk)
        self.button_compare.clicked.connect(self.open_compare)

        # các thiết lập trang trí cho các thuộc tính
        self.setStyleSheet("""
            QMainWindow, QDialog {
                background-color: #F3F6FC;
            }
            QWidget {
                font-family: "Segoe UI";
                font-size: 10pt;
                color: #24324A;
            }
            QPushButton {
                background-color: #FFFFFF;
                color: #24324A;
                border: 1px solid #D6DFEE;
                border-radius: 9px;
                padding: 10px 14px;
                min-height: 20px;
                font-weight: 600;
            }
            QPushButton:hover {
                background-color: #EAF1FF;
                border: 1px solid #8EACEE;
            }
            QPushButton:pressed {
                background-color: #DCE8FF;
            }
            QPushButton:disabled {
                background-color: #E8ECF3;
                color: #9AA6B8;
                border-color: #E0E5ED;
            }
            QPushButton#open {
                background-color: #2563EB;
                color: white;
                border: none;
            }
            QPushButton#analysis {
                background-color: #1D4ED8;
                color: white;
                border: none;
            }
            QPushButton#export {
                background-color: #0F9488;
                color: white;
                border: none;
            }
            QPushButton#statistical_table {
                background-color: #7654C8;
                color: white;
                border: none;
            }
            QPushButton#compare {
                background-color: #E8872D;
                color: white;
                border: none;
            }
            QPushButton#search {
                background-color: #0D9488;
                color: white;
                border: none;
            }
            QPushButton#o_f_lk {
                background-color: #E0F2FE;
                color: #075985;
                border: 1px solid #BAE6FD;
            }
            QLabel {
                color: #334155;
                font-size: 10pt;
            }
            QLabel#label_f_p_lg, QLabel#label_textedit,
            QLabel#label_evaluate, QLabel#label_statistics {
                color: #1E3A8A;
                font-size: 11pt;
                font-weight: 700;
                padding-top: 5px;
            }
            QLabel#label_search {
                color: #0F766E;
                font-weight: 700;
            }
            QLabel#label_data {
                background-color: #E8F1FF;
                color: #1E40AF;
                border: 1px solid #C9D9F5;
                border-radius: 9px;
                padding: 10px;
                font-weight: 600;
            }
            QTextEdit, QTextBrowser, QLineEdit, QSpinBox {
                background-color: #FFFFFF;
                border: 1px solid #CBD5E1;
                border-radius: 8px;
                padding: 8px;
                selection-background-color: #BFDBFE;
                selection-color: #1E293B;
            }
            QTextEdit:focus, QTextBrowser:focus, QLineEdit:focus,
            QSpinBox:focus {
                border: 1px solid #3B82F6;
            }
            /* Căn chỉnh riêng ô dự đoán ngôn ngữ */
            QTextBrowser#language_prediction {
                padding: 4px 8px;
            }
            QTableWidget {
                background-color: #FFFFFF;
                alternate-background-color: #F3F7FD;
                border: 1px solid #D5DEEC;
                border-radius: 8px;
                gridline-color: #E5EAF2;
                selection-background-color: #DBEAFE;
                selection-color: #1E3A8A;
            }
            QHeaderView::section {
                background-color: #E8EFFB;
                color: #1E3A8A;
                border: none;
                border-bottom: 1px solid #CBD5E1;
                padding: 9px;
                font-weight: 700;
            }
            QScrollBar:vertical {
                background: #F1F5F9;
                width: 10px;
                margin: 2px;
                border-radius: 5px;
            }
            QScrollBar::handle:vertical {
                background: #B8C7DC;
                min-height: 30px;
                border-radius: 5px;
            }
            QScrollBar::handle:vertical:hover {
                background: #8FA6C5;
            }
        """)
    # hàm mở tệp
    def open_file(self):
        # QFileDialog.getOpenFileName(tên tiêu đề ,tên tệp mở mặc định ,các tệp được lựa chọn)
        link, _ = QFileDialog.getOpenFileName(
        self, 
        "Select Document File",
        "",
        "Valid Files (*.txt *.docx *.pdf);;Text File (*.txt);;Word Document (*.docx);;PDF Document (*.pdf)")

        if link: # nếu link trống sẽ không thực hiện đk bên trong
            try:
                content = FileManager.read_file(link) #gọi hàm read_file() của lớp FileManager
                self.text_frame.setText(content) # ghi đè nội dung vào self.text_frame
            except Exception as e:
                QMessageBox.critical(self, "Lỗi đọc tệp", str(e))
                return

    # hàm phân tích tệp
    def analysis_file(self):
        # lấy toàn bộ chữ có trong self.text_frame , lọc bỏ các khoảng trắng dư ở đầu ,cuối và lưu vào biến content
        content = self.text_frame.toPlainText().strip()
        if not content:
            QMessageBox.warning(self, "Cảnh báo", "Vui lòng mở tệp hoặc nhập văn bản trước!") #hàm cảnh báo có âm thanh
            return

        analyzer = TextAnalyzer(content ,use_lk = self.use_lk) # gọi class lưu vào biến cho đỡ rối
        self.result = analyzer.statistic_file() # gọi hàm statistic_file() trong class TextAnalyzer
        self.result_predict_language = analyzer.r_predict_language # đây là thuộc tính của class TextAnalyzer() không phải hàm

        if not self.result or not self.result_predict_language:
            QMessageBox.warning(self, "Thông báo", "Không trích xuất được từ hợp lệ nào! hoặc không dự đoán ngôn ngữ của văn bản! " \
            "hoặc bạn chưa có tệp 'linking_verb.txt' hãy liên hệ với admin để được xử lý")
            return

        result = self.result
        # định dạng các thiết lập hiển thị và lấy giá trị của dict
        anounce = (f"📊 Tổng từ: {result['len_total_words']} | Số lượng từ độc nhất: {result['len_unique_words']} | "
                f"Mean: {result['avg_length']} | Median: {result['median_length']} | "
                f"Max: {result['max_length']} => {', '.join(result['word_max'])} | Min: {result['min_length']} => {', '.join(result['word_min'])}")
        self.label_data.setText(anounce) #ghi đè các giá lên self.label_data

        result_predict_language = self.result_predict_language
        self.text_predict_language.setText(result_predict_language) # ghi kết quả dự đoán vào self.text_predict_language

        result_evaluate = TextAnalyzer.evaluate(result)  #gọi hàm 
        self.text_evaluate.setText(result_evaluate) #ghi đè các giá lên 

        lists_top_word = result["top_words"] #lấy giá trị của dict

        top_table = self.spin_table.value() #lấy giá trị từ bảng
        if top_table > 0: #nếu giá trị mặc định thay đổi
            lists_top_word = lists_top_word[:top_table]

        self.table.setRowCount(len(lists_top_word)) #thiết lập số cột theo độ dài của toàn bộ các giá trị
        for row, (word, num) in enumerate(lists_top_word): #hàm enumerate() cho phép lấy index theo (word, num)
            self.table.setItem(row, 0, QTableWidgetItem(str(word))) # viết giá trị (từ) vào cột đầu
            self.table.setItem(row, 1, QTableWidgetItem(str(num))) # viết giá trị (số lần lặp) vào cột hai

        self.button_export.setEnabled(True) #hiện nút 
        self.button_statistical_table.setEnabled(True)
        self.button_search.setEnabled(True) 

    #hàm xuất tệp
    def export_file(self):
        #hàm QFileDialog.getSaveFileName(tên tiêu đề ,tên tệp mặc định ,bộ lọc)
        #trả về hai giá trị: đường dẫn tuyệt đối , tên bộ lọc
        # link, _  (tức là lấy đường dẫn tuyệt đối và bỏ giá trị tên bộ lọc)
        link, _ = QFileDialog.getSaveFileName(self, "Save CSV report", "analysis_report.csv", "CSV Files (*.csv)")
        if self.result["len_total_words"] < 500:
            # QMessageBox.question(tên tiêu đề ,thông báo ,nút "yes" / "no" ,mặc định nếu nhấn enter là thực hiện nút "no")
            reply = QMessageBox.question(self , "Xác nhận xuất tệp" ,
                    "Vì văn bản dưới 500 từ nên tệp xuất ra sẽ lãng phí tài nguyên!\nbạn có chắc muốn xuất tệp?",
                    QMessageBox.Yes|QMessageBox.No,
                    QMessageBox.No)
            # nhấn nút "no" ngắt câu lệnh không thực hiện xuất tệp
            if reply == QMessageBox.No:
                return
            
        if link:
            try:
                FileManager.export_report_csv(link, self.result ,self.spin_table.value()) #gọi hàm và xuất tệp
                QMessageBox.information(self, "Thông báo", f"Đã lưu báo cáo CSV thành công tại:\n{link}") #hàm thông báo có âm thanh
            except Exception as e:
                QMessageBox.critical(self, "Lỗi", f"Không thể xuất tệp CSV: {e}") #hàm cảnh báo có âm thanh
                return

    # hàm tra từ
    def search_word(self):
        # lấy các chữ mà người dùng nhập với đk loại bỏ khoảng trắng giữa đầu,cuối
        keyword_input = self.text_frame_search.text().strip()
        keyword = keyword_input.lower() #lấy thành chữ thường
        content = self.text_frame.toPlainText() #lấy toàn bộ kí tự trong văn bản
        content = content.replace("🔥 ", "").replace(" 🔥", "") #làm sạch lại văn bản gốc mỗi lần tra từ
        self.text_frame.setText(content) #cập nhật lại văn bản khi đã xóa các biểu tượng

        # nếu khung trống sẽ đưa ra thông báo
        if not keyword:
            QMessageBox.warning(self, "Cảnh báo","Vui lòng nhập từ vựng cần tra cứu trước")
            return
        
        # nếu giá trị có nằm trong danh sách từ độc quyền 
        if keyword in self.result["list_unique"]:
            # lọc các từ có lặp lại nếu từ nhập == từ đọc quyền thì trả về số lần lặp của kí tự đó và lưu vào count
            count = [int(count) for word ,count in self.result["all_top_words"] if keyword == word]

            # re.compile() để biên dịch một biểu thức (regex) ,re.IGNORECASE là không phân biệt chữ hoa ,chữ thường
            pattern = re.compile(r'\b' + keyword_input + r'\b', re.IGNORECASE) #(có sử dụng A.I)
            new_content = pattern.sub(r"🔥 \g<0> 🔥", content) #(có sử dụng A.I) => là 1 dạng regex đặc biệt giúp giữ nguyên từ vừa tìm thấy
            self.text_frame.setText(new_content)

            QMessageBox.information(self, "Thông báo" ,f"✅ Từ '{keyword}' lặp lại trong văn bản {count} lần")

        # nếu từ đó không có trong danh sách từ độc nhất (hay là ta nhập cụm từ)
        elif keyword not in self.result["list_unique"]:
            keyword = keyword.split() # tách các từ cách nhau bằng khoảng trắng trở thành 1 list
            result = self.result["all_valid_word"] # lấy giá trị từ từ điển có key là "all_valid_word"
            count = 0 # khởi tạo bộ đếm ban đầu
            for index ,_ in enumerate(result): # lấy index bỏ qua giá trị
                if keyword[0] == result[index]: #so sánh kí tự đầu người dùng nhập có nằm trong DS không (nếu có nó có index bao nhiêu)
                    result_final = result[index:index+len(keyword)] #lấy từ kí tự đầu đến kí tự cuối bằng với độ dài cụm từ người dùng nhập
                    if keyword[::] == result_final: #so sánh cụm từ người dùng nhập có bằng cụm từ có trong DS(toàn bộ văn bản) không
                        count += 1 # có thì +1 đơn vị

            keyword = " ".join(keyword) # nối danh sách trở thành một chuỗi cách nhau bởi khoảng trắng
            pattern = re.compile(re.escape(keyword_input), re.IGNORECASE)
            new_content = pattern.sub(r"🔥 \g<0> 🔥", content)
            self.text_frame.setText(new_content)
            if count >= 1: # >1 tức là có nằm trong danh sách
                QMessageBox.information(self , "Thông báo" ,f"✅ cụm từ 📍{keyword}📍 xuất hiện trong văn bản {count} lần")
            else: # không nằm trong danh sách
                QMessageBox.information(self ,"Thông báo",f"❌ từ hoặc cụm từ 📍{keyword}📍 xuất hiện trong văn bản {count} lần")            

    def export_statistical_table(self):
        # tương tụ chú thích hàm phía trên
        link, _ = QFileDialog.getSaveFileName(self, "Save statistical table" ,"statistical_report" ,"PNG Files (*.png);;JPG Files (*.jpg)") 

        top_data = self.result["top_words"]

        top_chart = self.spin_chart.value()
        top_data = top_data[:top_chart]
        
        words = [word[0] for word in top_data]

        if len(words) < 25:
            reply = QMessageBox.question(self , "Xác nhận xuất hình ảnh" ,
                    "Vì không đủ 25 từ lặp lại nhiều nhất nên tệp xuất ra sẽ lãng phí tài nguyên!\nbạn có chắc muốn xuất hình ảnh?",
                    QMessageBox.Yes|QMessageBox.No,
                    QMessageBox.No)

            if reply == QMessageBox.No:
                return
        
        if link:
            try:
                words = [word[0] for word in top_data] #duyệt từng phần từ từ vựng
                counts = [count[1] for count in top_data] #duyệt từng phần từ số đếm

                counts.reverse() #hàm đảo ngược , lấy từ thấp đến cao
                words.reverse()

                plt.figure(figsize=(14, 6)) #kích thước hình ảnh rộng 14 ince ,cao 6 ince

                # hàm tạo lưới
                plt.grid(axis="y",
                linestyle="solid",
                color='black',
                linewidth=1)

                # Hàm tạo biểu đồ dạng cột
                plt.bar(words ,counts)
                plt.title(f"{len(top_data)} từ lặp lại nhiều nhất",fontsize=18 ,family="Times new roman")
                plt.xlabel("Từ vựng",fontsize=16 ,family="Times new roman")
                plt.xticks(rotation= -45)
                plt.ylabel("Tần suất", fontsize=16 ,family="Times new roman")
                plt.tight_layout()
                plt.savefig(link, dpi=300) # xuất hình ảnh ra link , với độ phân giải 300 , càng lớn thì càng nét
                plt.close()

                QMessageBox.information(self, "Thông báo", f"Đã lưu thành công báo cáo thống kê vào:\n{link}")
            except Exception as e:
                QMessageBox.critical(self,"Lỗi", f"Không thể xuất hình ảnh thống kê: {e}")
                return

    # hàm bật/tắt chế độ lọc từ nối
    def o_f_lk(self):
        self.use_lk = not self.use_lk # biến để thay đổi chế độ lọc / không lọc (mặc định là lọc)

        if self.use_lk: # nếu ở chế độ lọc
            self.button_o_f_lk.setText("Chế độ đang lọc các từ nối")
            self.button_o_f_lk.setStyleSheet("background-color: #24fc03;") #màu nền là màu xanh
        else:
            self.button_o_f_lk.setText("Chế độ đang không lọc các từ nối")
            self.button_o_f_lk.setStyleSheet("background-color: #fc0303;") #màu nền là màu đỏ

        if self.result: # nếu văn bản đã đc phân tích mà ta bấm đổi chế độ
            self.analysis_file() # gọi lại hàm phân tích để cập nhật kết quả ở chế độ đang chọn

    def open_compare(self):
        # đưa văn bản đang có ở khung chính sang ô A của cửa sổ so sánh
        self.compare_window = CompareWindow(self, self.text_frame.toPlainText().strip())
        self.compare_window.show()
if __name__ == "__main__": #kiểm tra chương trình có chạy trức tiếp không
    app = QApplication(sys.argv) #khởi tạo ứng dụng ,sys.argv cho phép nhận tham số
    mainwindow = MainWindow() #tạo cửa sổ chính
    mainwindow.showMaximized() #hiển thị lên full màn hình (mặc định cửa sổ bị ẩn)
    sys.exit(app.exec_()) #app.exec_() cho phép ứng dụng luôn chạy , nếu ta bấm exit nó sẽ trả về giá trị để sys.exit() tắt ứng dụng

