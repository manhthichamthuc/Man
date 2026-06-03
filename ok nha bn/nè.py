from struct import pack
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl import Workbook
from tkinter import filedialog

root = tk.Tk()
root.title("Quản lý nhân viên")
root.geometry("1500x700")
root.resizable(False, False)
root.configure(bg="#f5f5f5")
root.withdraw()
# BIẾN TOÀN CỤC
employees = []
current_id = 1
selected_id = None

# pip install openpyxl









def login_window():
    login = tk.Toplevel(root)
    login.title("Đăng nhập")
    bg="blue"
    login.configure(bg=bg)
    login.geometry("400x300")
    login.resizable(False, False)
    login.grab_set()

    tk.Label(
        login, 
        text="ĐĂNG NHẬP HỆ THỐNG",
        bg="red",
        fg="#333333",
        font=("Arial", 20, "bold")
    ).pack(pady=25)
    tk.Label(login, text="Tài khoản", bg="white", font=("Arial", 10, "bold")).pack(anchor="w", padx=45)
    username_entry = tk.Entry(login, font=("Arial", 11))
    username_entry.pack(fill="x", padx=45, pady=(8, 16), ipady=5)
    tk.Label(login, text="Mật khẩu", bg="white", font=("Arial", 10, "bold")).pack(anchor="w", padx=45)
    password_entry = tk.Entry(login, font=("Arial", 11), show="*")
    password_entry.pack(fill="x", padx=45, pady=(8, 20), ipady=5)

    def check_login():
        username = username_entry.get()
        password = password_entry.get()

        if username == "admin" and password == "admin123":
            login.destroy()
            root.deiconify()
        else:
            messagebox.showerror("Lỗi", "Tài khoản hoặc mật khẩu không đúng")
    tk.Button(
        login,
        text="Đăng nhập",
        command=check_login,
        font=("Arial", 12),
        bg="lightblue"
    ).pack(pady=12, ipady=6, ipadx=10)


def logout():
    confirm = messagebox.askyesno("Xác nhận", "Bạn có chắc muốn đăng xuất?")
    if confirm:
        clear_form()
        search_entry.delete(0, tk.END)
        login_window(),
        root.withdraw()






    tk.Label(
        login,
        text="Tài khoản",
        bg="orange",
        fg="#333333",
        font=("Arial", 12)
    ).pack(pady=10)

    entry = tk.Entry(
        login,
        font=("Arial", 12),
        bd=0,
        background ="white"
    ).pack(fill="x", padx=66, pady=(8, 16), ipady=5)
    

    tk.Label(
        login,
        text="Mật khẩu",
        bg="orange",
        fg="#333333",
        font=("Arial", 12)
    ).pack(pady=10)
    
    entry = tk.Entry(
        login,
        font=("Arial", 12),
        bd=0,
        background ="white",
        show="*"
    ).pack(fill="x", padx=66, pady=(8, 16), ipady=5)
    
    







# ================= HÀM XÓA FORM =================
def clear_form():
    global selected_id

    name_entry.delete(0, tk.END)
    age_entry.delete(0, tk.END)
    salary_entry.delete(0, tk.END)
    position_combo.set("")
    selected_id = None


# ================= HÀM HIỂN THỊ BẢNG =================
def load_table(data=None):
    for i in tree.get_children():
        tree.delete(i)

    if data is None:
        data = employees

    for emp in data:
        tree.insert("", tk.END, values=emp)


# ================= HÀM THÊM NHÂN VIÊN =================
def add_employee():
    global current_id

    name = name_entry.get()
    age = age_entry.get()
    position = position_combo.get()
    salary = salary_entry.get()

    if name == "" or age == "" or position == "" or salary == "":
        messagebox.showwarning("Cảnh báo", "Vui lòng điền đầy đủ thông tin")
        return

    employees.append((current_id, name, age, position, salary))
    current_id += 1

    load_table()
    clear_form()

    messagebox.showinfo("Thành công", "Thêm nhân viên thành công")


# ================= HÀM CHỌN NHÂN VIÊN =================
def select_employee(event):
    global selected_id

    selected = tree.focus()

    if selected == "":
        return

    values = tree.item(selected, "values")

    name_entry.delete(0, tk.END)
    age_entry.delete(0, tk.END)
    salary_entry.delete(0, tk.END)
    position_combo.set("")

    name_entry.insert(0, values[1])
    age_entry.insert(0, values[2])
    position_combo.set(values[3])
    salary_entry.insert(0, values[4])

    selected_id = int(values[0])


# ================= HÀM SỬA NHÂN VIÊN =================
def edit_employee():
    global selected_id

    if selected_id is None:
        messagebox.showwarning("Cảnh báo", "Vui lòng chọn nhân viên cần sửa")
        return

    name = name_entry.get()
    age = age_entry.get()
    position = position_combo.get()
    salary = salary_entry.get()

    if name == "" or age == "" or position == "" or salary == "":
        messagebox.showwarning("Cảnh báo", "Vui lòng điền đầy đủ thông tin")
        return

    for i in range(len(employees)):
        if employees[i][0] == selected_id:
            employees[i] = (selected_id, name, age, position, salary)
            break

    load_table()
    clear_form()

    messagebox.showinfo("Thành công", "Sửa nhân viên thành công")


# ================= HÀM XÓA NHÂN VIÊN =================
def delete_employee():
    global selected_id, employees

    if selected_id is None:
        messagebox.showwarning("Cảnh báo", "Vui lòng chọn nhân viên cần xóa")
        return

    confirm = messagebox.askyesno(
        "Xác nhận",
        "Bạn có chắc muốn xóa nhân viên này?"
    )

    if confirm:
        employees = [emp for emp in employees if emp[0] != selected_id]
        load_table()
        clear_form()
        messagebox.showinfo("Thành công", "Xóa nhân viên thành công")


# ================= HÀM TÌM KIẾM =================
def search_employee():
    keyword = search_entry.get().lower()

    result = []

    for emp in employees:
        if keyword in emp[1].lower() or keyword in emp[3].lower():
            result.append(emp)

    load_table(result)
    
    
    
def sort_employee():
    sort_type = sort_combo.get()
    if sort_type == "Tên A-Z":
        employees.sort(key=lambda x: x[1].lower())
    elif sort_type == "Lương tăng dần":
        employees.sort(key=lambda x: int(x[4]))
    elif sort_type == "Lương giảm dần":
        employees.sort(key=lambda x: int(x[4]), reverse=True)



def xuat_thongke():
    if len(employees) == 0:
        messagebox.showwarning("Cảnh báo", "Không có nhân viên nào để thống kê")
        return
    file_path = filedialog.asksaveasfilename(
        title="Lưu file thống kê",
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )
    if file_path:
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "Thống kê nhân viên"
    ws.append([])
    ws.append(["ID", "Tên", "Tuổi", "Chức vụ", "Lương"])
    for emp in employees:
        ws.append([
            emp[0],
            emp[1],
            emp[2],
            emp[3],
            int(emp[4])
        ])
    total_employees = len(employees)
    total_salary = sum(int(emp[4]) for emp in employees)
    avg_salary = 0
    if total_employees > 0:
        avg_salary = total_salary / total_employees
    position = {}
    for i in employees:
        position = emp[3]
        if position in position:
            position[position] += 1
        else:
            position[position] = 1
    ws.append([])
    ws.append(["Thống kê tổng hợp"])
    ws.append(["Tổng số nhân viên", total_employees])
    ws.append(["Tổng lương", total_salary])
    ws.append(["Trung bình lương", avg_salary])
    ws.append([])
    ws.append(["Thống kê theo chức vụ"])
    ws.append(["Chức vụ", "Số lượng"])
    ws.save(file_path)
    messagebox.showinfo("Thành công", f"Thống kê đã được lưu vào {file_path}")


def Thong_ke_window():
    Thong_ke = tk.Toplevel(root)
    Thong_ke.title("Thống kê nhân viên")
    Thong_ke.geometry("700x500")
    Thong_ke.configure(bg="#f5f5f5")
    Thong_ke.resizable(False, False)
    tk.Label(
        Thong_ke,
        text="THỐNG KÊ NHÂN VIÊN",
        font=("Arial", 18, "bold"),
        bg="#f5f5f5",
        fg="#333333"
    ).pack(pady=20)
    total_employee = len(employees)
    total_salary = 0
    for emp in employees:
        total_salary += int(emp[4])
    avg_salary = 0
    if total_employee > 0:
        avg_salary = total_salary / total_employee
    stats_frame = tk.Frame(Thong_ke, bg="white", bd=1, relief="solid")
    stats_frame.pack(padx=30, pady=20, fill="both", expand=True)
    tk.Label(
        stats_frame,
        text=f"Tổng số nhân viên: {total_employee}",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#2196F3"
    ).pack(anchor="w", padx=30, pady=20)
    tk.Label(
        stats_frame,
        text=f"Tổng lương: {total_salary:,} VNĐ",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#4CAF50"
    ).pack(anchor="w", padx=30, pady=20)
    tk.Label(
        stats_frame,
        text=f"Lương trung bình: {avg_salary:,.0f} VNĐ",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#FF9800"
    ).pack(anchor="w", padx=30, pady=20)
    positions = {}
    for emp in employees:
        position = emp[3]
        if position in positions:
            positions[position] += 1
        else:
            positions[position] = 1
    tk.Label(
        stats_frame,
        text="Thống kê theo chức vụ:",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#F44336"
    ).pack(anchor="w", padx=30, pady=(20, 10))

    for position, count in positions.items():
        tk.Label(
            stats_frame,
            text=f"{position}: {count}",
            font=("Arial", 12),
            bg="white",
            fg="#333333"
        ).pack(anchor="w", padx=30, pady=5)

tk.Button(
    Thong_ke,
    text="Xuất thống kê",
    bg="#4CAF50",
    fg="white",
    font=("Arial", 10, "bold"),
    bd=0,
    relief="flat",
    cursor="hand2",
    activebackground="#4CAF50",
    activeforeground="white",
    command=xuat_thongke
).pack(pady=12, ipady=6, ipadx=10)







# ================= HÀM chuyển về phần đăng nhập =================
tk.Button(
    root,
    text="Đăng xuất",
    bg="#f5f5f5",
    font=("Arial", 10),
    command=logout
).pack(side="bottom", pady=20, anchor="e", padx=20)






# Hàm chuyển sang trang thống kê
def Thong_ke_window():
    Thong_ke = tk.Toplevel(root)
    Thong_ke.title("Thống kê nhân viên")
    Thong_ke.geometry("700x500")
    Thong_ke.configure(bg="#f5f5f5")
    Thong_ke.resizable(False, False)

    # Tiêu đề
    tk.Label(
        Thong_ke,
        text="THỐNG KÊ NHÂN VIÊN",
        font=("Arial", 18, "bold"),
        bg="#f5f5f5",
        fg="#333333"
    ).pack(pady=20)

    # Tổng nhân viên
    total_employee = len(employees)

    total_salary = 0

    for emp in employees:
        total_salary += int(emp[4])

    avg_salary = 0

    if total_employee > 0:
        avg_salary = total_salary / total_employee

    # Frame thống kê
    stats_frame = tk.Frame(Thong_ke, bg="white", bd=1, relief="solid")
    stats_frame.pack(padx=30, pady=20, fill="both", expand=True)

    tk.Label(
        stats_frame,
        text=f"Tổng số nhân viên: {total_employee}",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#2196F3"
    ).pack(anchor="w", padx=30, pady=20)

    tk.Label(
        stats_frame,
        text=f"Tổng lương: {total_salary:,} VNĐ",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#4CAF50"
    ).pack(anchor="w", padx=30, pady=20)

    tk.Label(
        stats_frame,
        text=f"Lương trung bình: {avg_salary:,.0f} VNĐ",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#FF9800"
    ).pack(anchor="w", padx=30, pady=20)

    # Thống kê theo chức vụ
    positions = {}

    for emp in employees:
        position = emp[3]

        if position in positions:
            positions[position] += 1
        else:
            positions[position] = 1

    tk.Label(
        stats_frame,
        text="Thống kê theo chức vụ:",
        font=("Arial", 14, "bold"),
        bg="white",
        fg="#F44336"
    ).pack(anchor="w", padx=30, pady=(20, 10))




 






# ================= HÀM LÀM MỚI =================
def refresh_table():
    global selected_id

    search_entry.delete(0, tk.END)
    name_entry.delete(0, tk.END)
    age_entry.delete(0, tk.END)
    salary_entry.delete(0, tk.END)
    position_combo.set("")

    selected_id = None

    tree.selection_remove(tree.selection())
    tree.focus("")

    load_table(employees)


# ================= FRAME TRÁI =================
left_frame = tk.Frame(root, bg="white", width=300)
left_frame.pack(side="left", fill="y")

title_left = tk.Label(
    left_frame,
    text="THÔNG TIN NHÂN VIÊN",
    bg="white",
    fg="#333333",
    font=("Arial", 15, "bold")
)
title_left.pack(pady=(45, 25))


def create_label(text):
    return tk.Label(
        left_frame,
        text=text,
        bg="white",
        fg="#333333",
        font=("Arial", 10, "bold"),
        anchor="w"
    )


def create_entry():
    entry = tk.Entry(
        left_frame,
        font=("Arial", 11),
        bd=0,
        highlightthickness=1,
        highlightbackground="#999999",
        highlightcolor="#999999"
    )
    return entry


# Tên nhân viên
create_label("Tên nhân viên").pack(fill="x", padx=28)
name_entry = create_entry()
name_entry.pack(fill="x", padx=34, pady=(8, 16), ipady=5)

# Tuổi
create_label("Tuổi").pack(fill="x", padx=28)
age_entry = create_entry()
age_entry.pack(fill="x", padx=34, pady=(8, 16), ipady=5)

# Chức vụ
create_label("Chức vụ").pack(fill="x", padx=28)
position_combo = ttk.Combobox(
    left_frame,
    values=["Nhân viên", "Quản lý", "Kế toán", "Giám đốc"],
    state="readonly",
    font=("Arial", 10)
)
position_combo.pack(fill="x", padx=34, pady=(8, 16), ipady=3)

# Lương
create_label("Lương").pack(fill="x", padx=28)
salary_entry = create_entry()
salary_entry.pack(fill="x", padx=34, pady=(8, 18), ipady=5)


def make_button(text, color, command):
    return tk.Button(
        left_frame,
        text=text,
        bg=color,
        fg="white",
        font=("Arial", 10, "bold"),
        bd=0,
        relief="flat",
        cursor="hand2",
        activebackground=color,
        activeforeground="white",
        command=command
    )


btn_add = make_button("Thêm", "#4CAF50", add_employee)
btn_add.pack(fill="x", padx=46, pady=6, ipady=8)

btn_edit = make_button("Sửa", "#FF9800", edit_employee)
btn_edit.pack(fill="x", padx=46, pady=6, ipady=8)

btn_delete = make_button("Xóa", "#F44336", delete_employee)
btn_delete.pack(fill="x", padx=46, pady=6, ipady=8)

btn_refresh = make_button("Làm mới", "#757575", refresh_table)
btn_refresh.pack(fill="x", padx=46, pady=6, ipady=8)


# ================= FRAME PHẢI =================
right_frame = tk.Frame(root, bg="white")
right_frame.pack(side="right", fill="both", expand=True, padx=(20, 0))

title_right = tk.Label(
    right_frame,
    text="DANH SÁCH NHÂN VIÊN",
    bg="white",
    fg="#333333",
    font=("Arial", 15, "bold")
)
title_right.pack(pady=(45, 25))


# ================= THANH TÌM KIẾM =================
search_frame = tk.Frame(right_frame, bg="white")
search_frame.pack()

search_entry = tk.Entry(
    search_frame,
    font=("Arial", 11),
    bd=0,
    highlightthickness=1,
    highlightbackground="#aaaaaa",
    highlightcolor="#aaaaaa",
    width=40
)
search_entry.pack(side="left", ipady=6)

search_btn = tk.Button(
    search_frame,
    text="Tìm kiếm",
    bg="#2196F3",
    fg="white",
    font=("Arial", 10, "bold"),
    bd=0,
    relief="flat",
    cursor="hand2",
    width=12,
    activebackground="#2196F3",
    activeforeground="white",
    command=search_employee
)
search_btn.pack(side="left", padx=12, ipady=6)


from tkinter import ttk

sort_combo = ttk.Combobox(
    search_frame,
    values=[
        "Tên A-Z",
        "Tên Z-A",
        "Lương tăng dần",
        "Lương giảm dần"
    ],
    state="readonly",
    font=("Arial", 10),
    width=15
)

sort_combo.set("Sắp xếp theo")
sort_combo.pack(side="left", padx=8, ipady=4)

sort_btn = tk.Button(
    search_frame,
    text="Sắp xếp",
    bg="#9C27B0",
    fg="white",
    font=("Arial", 10, "bold"),
    bd=0,
    relief="flat",
    cursor="hand2",
    width=10,
    activebackground="#9C27B0",
    activeforeground="white",
    command=sort_employee
)

sort_btn.pack(side="left", padx=8, ipady=6)

thong_ke_btn= tk.Button(
    search_frame, 
    text="Thống kê", 
    bg= "#4CAF50", 
    fg="white", 
    font=("Arial", 10, "bold"), 
    bd = 0, 
    relief="flat", 
    cursor="hand2", 
    width=12, 
    activebackground="#4CAF50", 
    activeforeground="white", 
    command=Thong_ke_window
)
thong_ke_btn.pack(side="left", ipady=6)
















# ================= BẢNG DANH SÁCH =================
table_frame = tk.Frame(right_frame, bg="white")
table_frame.pack(fill="both", expand=True, padx=(0, 35), pady=(20, 20))

columns = ("ID", "Tên", "Tuổi", "Chức vụ", "Lương")

tree = ttk.Treeview(
    table_frame,
    columns=columns,
    show="headings"
)

tree.heading("ID", text="ID")
tree.heading("Tên", text="Tên")
tree.heading("Tuổi", text="Tuổi")
tree.heading("Chức vụ", text="Chức vụ")
tree.heading("Lương", text="Lương")

tree.column("ID", width=70, anchor="center")
tree.column("Tên", width=190, anchor="center")
tree.column("Tuổi", width=90, anchor="center")
tree.column("Chức vụ", width=180, anchor="center")
tree.column("Lương", width=130, anchor="center")

scrollbar = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
tree.configure(yscrollcommand=scrollbar.set)

tree.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

tree.bind("<<TreeviewSelect>>", select_employee)









login_window()
root.mainloop()




