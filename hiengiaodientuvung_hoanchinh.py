import os
import pandas as pd
import random
import sys
from PyQt6.QtWidgets import QApplication, QWidget
from tuvung import *  # file giao diện .py sinh từ Qt Designer

# ===== BIẾN TOÀN CỤC =====
TIEN_DO_FILE = "tien_do.xlsx"
list_of_lists = []
D = 0
T = 0
randomlist = []
file_path = ""


# ===== HÀM 1: ĐÁNH GIÁ KẾT QUẢ HỌC =====
def danhgia(D, T):
    if T == 0:
        return "Chưa có dữ liệu để đánh giá."
    ti_le_dung = D / T
    if ti_le_dung <= 0.25:
        return f"Tỉ lệ đúng: {ti_le_dung:.2f}\nBạn mất gốc rồi 😭\nNgày mai ôn lại liền nha."
    elif ti_le_dung <= 0.5:
        return f"Tỉ lệ đúng: {ti_le_dung:.2f}\nBạn thuộc ít quá 😅\n2 ngày sau ôn lại nhé."
    elif ti_le_dung <= 0.65:
        return f"Tỉ lệ đúng: {ti_le_dung:.2f}\nBạn chưa thuộc lắm 🤔\n3 ngày sau ôn lại nhé."
    elif ti_le_dung <= 0.8:
        return f"Tỉ lệ đúng: {ti_le_dung:.2f}\nTạm ổn rồi 😌\n4 ngày sau ôn lại nhé."
    else:
        return f"Tỉ lệ đúng: {ti_le_dung:.2f}\nXuất sắc 🎉\nTuần sau ôn lại nhé!"


# ===== HÀM 2: BẮT ĐẦU HỌC =====
def bat_dau_hoc():
    global list_of_lists, D, T, randomlist, file_path
    try:
        a = form.lnenhapfile.text().strip()
        if a == "":
            form.lnetienganh.setText("⚠️ Vui lòng nhập đường dẫn file Excel!")
            return

        DataFrame = pd.read_excel(a)
        file_path = a
        list_of_lists = DataFrame.values.tolist()
        D = 0
        T = 0
        form.txtlannhapsai_2.setText(f"{D} / {T}")
        form.progress_tiledungsai.setValue(0)
        hien_tu_moi()
        form.txtloikhuyen.setText("✅ Bắt đầu học thôi nào!")
    except FileNotFoundError:
        form.lnetienganh.setText("Không tìm thấy file! Hãy nhập lại chính xác nhé.")
    except Exception as e:
        form.lnetienganh.setText(f"Lỗi: {e}")


# ===== HÀM 3: HIỂN THỊ TỪ MỚI =====
def hien_tu_moi():
    global randomlist
    if list_of_lists:
        randomlist = random.choice(list_of_lists)
        form.lnetienganh.setText(randomlist[0])
        form.lnetiengviet.clear()
    else:
        form.lnetienganh.setText("🎯 HOÀN THÀNH!")
        form.lnetiengviet.setText("")
        k = danhgia(D, T)
        form.txtloikhuyen.setText(k)


# ===== HÀM 4: KIỂM TRA ĐÁP ÁN =====
def kiem_tra_dap_an():
    global randomlist, D, T, list_of_lists
    try:
        if not list_of_lists:
            form.txtloikhuyen.setText("⚠️ Hãy nhấn 'Bắt đầu học' hoặc 'Ôn lại từ sai' trước!")
            return

        b = form.lnetiengviet.text().strip()
        if not b:
            form.txtloikhuyen.setText("⚠️ Bạn chưa nhập nghĩa!")
            return

        T += 1
        tu_av = randomlist[0]
        tu_tv = randomlist[1]

        if b.lower() == tu_tv.lower():
            D += 1
            ketqua = "Đúng"
            form.txtloikhuyen.setText(f"✅ Chính xác! '{tu_av}' = '{tu_tv}'")
            if randomlist in list_of_lists:
                list_of_lists.remove(randomlist)
        else:
            ketqua = "Sai"
            form.txtloikhuyen.setText(f"❌ Sai rồi! '{tu_av}' nghĩa là '{tu_tv}'")

        luu_tien_do_tu(tu_av, tu_tv, ketqua)
        form.txtlannhapsai_2.setText(f"{D} / {T}")
        if T > 0:
            form.progress_tiledungsai.setValue(int((D / T) * 100))

        if len(list_of_lists) > 0:
            hien_tu_moi()
        else:
            form.lnetienganh.setText("🎯 ĐÃ HỌC XONG!")
            form.lnetiengviet.clear()
            k = danhgia(D, T)
            form.txtloikhuyen.setText(k)

    except Exception as e:
        form.txtloikhuyen.setText(f"Lỗi khi kiểm tra: {e}")


# ===== HÀM 5: LƯU TIẾN ĐỘ =====
def luu_tien_do_tu(tu_av, tu_tv, ketqua):
    record_moi = {"TuTiengAnh": tu_av, "TuTiengViet": tu_tv, "KetQua": ketqua}
    try:
        if os.path.exists(TIEN_DO_FILE):
            df_cu = pd.read_excel(TIEN_DO_FILE)
            df_moi = pd.concat([df_cu, pd.DataFrame([record_moi])], ignore_index=True)
        else:
            df_moi = pd.DataFrame([record_moi])
        df_moi.to_excel(TIEN_DO_FILE, index=False)
    except Exception as e:
        form.txtloikhuyen.setText(f"Lỗi lưu tiến độ: {e}")


# ===== HÀM 6: ÔN LẠI TỪ SAI =====
def on_lai_tu_sai():
    global D, T, list_of_lists
    try:
        if not os.path.exists(TIEN_DO_FILE):
            form.txtloikhuyen.setText("⚠️ Chưa có dữ liệu để ôn lại!")
            return

        df = pd.read_excel(TIEN_DO_FILE)
        df_sai = df[df["KetQua"] == "Sai"]

        if df_sai.empty:
            form.txtloikhuyen.setText("🎉 Không còn từ sai để ôn lại!")
            return

        list_of_lists = df_sai[["TuTiengAnh", "TuTiengViet"]].values.tolist()
        D = 0
        T = 0
        form.progress_tiledungsai.setValue(0)
        form.txtlannhapsai_2.setText("0 / 0")
        form.txtloikhuyen.setText("🔁 Bắt đầu ôn lại các từ sai nhé!")
        hien_tu_moi()

    except Exception as e:
        form.txtloikhuyen.setText(f"Lỗi khi ôn lại: {e}")


# ===== KHỞI TẠO GIAO DIỆN =====
app = QApplication(sys.argv)
window = QWidget()
form = Ui_Form()
form.setupUi(window)

form.btnbatdauhoc.clicked.connect(bat_dau_hoc)
form.btnsubmit.clicked.connect(kiem_tra_dap_an)
form.btn_hoclai.clicked.connect(on_lai_tu_sai)

window.show()
app.exec()
