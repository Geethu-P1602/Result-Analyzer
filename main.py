import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import pandas as pd
import pdfplumber
from openpyxl import Workbook
from PIL import ImageTk, Image
import os

class PDFTableExtractorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF Table Extractor")
        root.geometry('500x700')

        self.pdf_folder_path = r"C:\Users\TECH\OneDrive\Desktop\result analyzer\semester_pdfs"
        self.semester_selection = tk.StringVar()
        self.pdf_files = {
            "S1": "semester 1.pdf",
            "S2": "semester 2.pdf",
            "S3": "semester 3.pdf",
            "S4": "semester 4.pdf",
            "S5": "semester 5.pdf",
        }

        self.pdf_file_path = None
        self.data_frame = None
        self.sgpa_values = {}  # Dictionary to store SGPA values for each student

        self.create_widgets()

    def create_widgets(self):
        # Create a frame to hold the image and header label
        header_frame = tk.Frame(self.root, bg="#B05D8D")
        header_frame.pack(fill="x", pady=10)

        # Header Label
        header_label = tk.Label(header_frame, text="RESULT ANALYZER", font=("verdana", "24", "bold"), fg="#FFFFFF",
                                bg="#B05D8D")
        header_label.pack(pady=10)

        # Importing and displaying the image
        the_image = ImageTk.PhotoImage(
            Image.open(r"C:\Users\TECH\OneDrive\Desktop\result analyzer\result_img.png.jpg").resize((50, 50),
                                                                                                     Image.LANCZOS))
        image_label = tk.Label(header_frame, image=the_image, bg="#B05D8D")
        image_label.image = the_image
        image_label.pack(side="top", pady=(0, 10))

        # File Selection
        self.file_label = tk.Label(self.root, text="Selected Semester: No semester selected")
        self.file_label.pack(pady=10)

        self.semester_combo = ttk.Combobox(self.root, textvariable=self.semester_selection,
                                           values=list(self.pdf_files.keys()), state="readonly")
        self.semester_combo.pack(pady=10)
        self.semester_combo.bind('<<ComboboxSelected>>', self.on_semester_select)

        # Create Excel Button
        excel_button = tk.Button(self.root, text="Create Excel File", command=self.create_excel)
        excel_button.pack(pady=10)

        # Combo Box for First Column Data
        self.column_data_label = tk.Label(self.root, text="Select Register Number of the Student:")
        self.column_data_label.pack(pady=5)

        self.column_data_combo = ttk.Combobox(self.root, state="readonly")
        self.column_data_combo.pack(pady=10)

        self.stud_label = tk.Label(self.root, text="Selected Student: No student selected", font=("Helvetica", 14))
        self.stud_label.pack(pady=10)

        # Treeview for subjects and grades
        self.style = ttk.Style()
        self.style.configure("Treeview.Heading", font=("Helvetica", 12, "bold"))
        self.style.configure("Treeview", rowheight=25)

        self.tree = ttk.Treeview(self.root, columns=('Subject', 'Grade'), show='headings')
        self.tree.heading('Subject', text='Subject')
        self.tree.heading('Grade', text='Grade')
        self.tree.column('Subject', anchor='center', width=200)
        self.tree.column('Grade', anchor='center', width=100)
        self.tree.pack(pady=10, fill='x')

        # Apply the style to add a separator line
        self.style.map("Treeview", background=[("selected", "#D3D3D3")], foreground=[("selected", "black")])
        self.style.layout("Treeview", [("Treeview.field", {"sticky": "nswe"})])
        self.style.configure("Treeview", rowheight=25, font=("Helvetica", 10), bordercolor="#B05D8D",
                             borderwidth=2)

        self.l_sgpa = tk.Label(self.root, text=" ", font=("Helvetica", 14))
        self.l_sgpa.pack(pady=5)

        # Label to display CGPA
        self.l_cgpa = tk.Label(self.root, text="CGPA: ", font=("Helvetica", 14))
        self.l_cgpa.pack(pady=5)

    def on_semester_select(self, event=None):
        selected_semester = self.semester_selection.get()
        if selected_semester in self.pdf_files:
            self.pdf_file_path = os.path.join(self.pdf_folder_path, self.pdf_files[selected_semester])
            self.file_label.config(text=f"Selected file: {self.pdf_file_path}")
            self.extract_tables_and_build_dataframe()


    def extract_tables_and_build_dataframe(self):
        pdf = pdfplumber.open(self.pdf_file_path)
        newtab = []
        start_extraction = False

        # Find the starting page index for extraction
        start_page_idx = 0
        for i in range(len(pdf.pages)):
            p0 = pdf.pages[i]
            text = p0.extract_text()
            if "LTKR" in text or "TKR" in text:
                start_page_idx = i
                break

        for i in range(start_page_idx, len(pdf.pages)):
            p0 = pdf.pages[i]
            table = p0.extract_table()
            if table:
                for row in table:
                    if ("TKR" in row or "LTKR" in row) or ("TKR" in row[0] or "LTKR" in row[0]):
                        start_extraction = True
                        newtab.extend(table)
                        break

        if start_extraction:
            df = pd.DataFrame(newtab, columns=['Register No', 'Course Code (Grade)'])
            df.to_csv("result.csv", index=False, encoding="utf-8")

            reg_no = df['Register No'].tolist()
            self.column_data_combo['values'] = reg_no
            self.column_data_combo.bind('<<ComboboxSelected>>', self.on_combobox_select)
        else:
            messagebox.showwarning("Warning", "No matching 'Register No' found in the PDF.")

            

    def on_combobox_select(self, event):
        selected_item = self.column_data_combo.get()
        df = pd.read_csv("result.csv", encoding="utf-8")
        select_stud = df.loc[df['Register No'] == selected_item]
        sel_list = select_stud.values.flatten().tolist()

        # Display student name
        df = pd.read_csv("stud_reg_name.csv", encoding="utf-8")
        select_name = df.loc[df['Register No'] == selected_item]
        sel_list_name = select_name.values.flatten().tolist()
        self.stud_label.config(text=f"Student Name: {sel_list_name[1]}")

        res_list = sel_list[1].split(", ")
        sub = []
        grade = []
        for i in res_list:
            sub.append(i[:6])
            grade.append(i[7:9])

        for idx, ele in enumerate(grade):
            grade[idx] = ele.replace(')', '')

        sub_name1 = []
        tot_cred = []
        df = pd.read_csv('sub_credit1.csv', encoding="utf-8")
        for i in sub:
            sub_name = df.loc[df['code'] == i]
            sub_values = sub_name.values.flatten().tolist()
            if len(sub_values) > 1:
                sub_name1.append(sub_values[1])
            else:
                sub_name1.append("Unknown")  # Handle missing data
            if len(sub_values) > 2:
                tot_cred.append(sub_values[2])
            else:
                tot_cred.append(0)  # Handle missing data

        # Clear previous treeview items
        for i in self.tree.get_children():
            self.tree.delete(i)

        # Insert new items
        for subject, grade_item in zip(sub_name1, grade):
            self.tree.insert('', 'end', values=(subject, grade_item))

        sgpa = []
        df = pd.read_csv("grade_point.csv", encoding="utf-8")
        for i in grade:
            if str(i) == 'S':
                sgpa.append(10)
            elif str(i) == 'A+':
                sgpa.append(9)
            elif str(i) == 'A':
                sgpa.append(8.5)
            elif str(i) == 'B+':
                sgpa.append(8)
            elif str(i) == 'B':
                sgpa.append(7.5)
            elif str(i) == 'C+':
                sgpa.append(7)
            elif str(i) == 'C':
                sgpa.append(6.5)
            elif str(i) == 'D':
                sgpa.append(6)
            elif str(i) == 'P':
                sgpa.append(5.5)
            else:
                sgpa.append(0)

        tot = map(int, tot_cred)
        tot1 = sum(tot)
        sg = 0
        for x, y in zip(sgpa, tot_cred):
            sg = sg + (x * int(y))
        finalsg = sg / tot1 if tot1 != 0 else 0  # Avoid division by zero
        status = "Passed"
        for i in sgpa:
            if i == 0:
                status = "Failed"
        self.l_sgpa.config(text=f"SGPA: {finalsg:.2f} ({status})")

        # Save SGPA to a CSV file
        self.save_sgpa_to_csv(selected_item, finalsg)

        # Calculate CGPA and display
        cgpa = self.calculate_cgpa(selected_item)
##        self.l_cgpa.config(text=f"CGPA: {cgpa:.2f}")

    def fetch_credit_from_csv(self, course_code):
        # Implement logic to fetch credits from CSV or database based on course code
        # Example implementation (replace with your actual logic)
        df = pd.read_csv('sub_credit1.csv', encoding="utf-8")
        sub_name = df.loc[df['code'] == course_code]
        sub_values = sub_name.values.flatten().tolist()
        if len(sub_values) > 2:
            return int(sub_values[2])
        else:
            return 0


            
    def calculate_sgpa(self, reg_no):
        df_result = pd.read_csv("result.csv", encoding="utf-8")
        df_sub_credit = pd.read_csv('sub_credit1.csv', encoding="utf-8")
        df_grade_point = pd.read_csv("grade_point.csv", encoding="utf-8")

        # Extract the grades for the given registration number
        select_stud = df_result.loc[df_result['Register No'] == reg_no]
        if select_stud.empty:
            return 0  # Return 0 if no data is found for the given registration number

        sel_list = select_stud.values.flatten().tolist()

        # Ensure that sel_list[1] is a string
        if not isinstance(sel_list[1], str):
            sel_list[1] = str(sel_list[1])

        res_list = sel_list[1].split(", ")

        sub = []
        grade = []
        for i in res_list:
            sub.append(i[:6])
            grade.append(i[7:9])

        for idx, ele in enumerate(grade):
            grade[idx] = ele.replace(')', '')

        tot_cred = []
        for i in sub:
            sub_name = df_sub_credit.loc[df_sub_credit['code'] == i]
            sub_values = sub_name.values.flatten().tolist()
            if len(sub_values) > 2:
                tot_cred.append(int(sub_values[2]))
            else:
                tot_cred.append(0)  # Handle missing data

        sgpa = []
        for i in grade:
            sgpa.append(self.calculate_grade_points(i))

        tot1 = sum(tot_cred)
        sg = 0
        for x, y in zip(sgpa, tot_cred):
            sg = sg + (x * y)
        finalsg = sg / tot1 if tot1 != 0 else 0  # Avoid division by zero
        return finalsg

    def calculate_grade_points(self, grade):
        # Define your own grade points calculation logic here
        if grade == 'S':
            return 10
        elif grade == 'A+':
            return 9
        elif grade == 'A':
            return 8.5
        elif grade == 'B+':
            return 8
        elif grade == 'B':
            return 7.5
        elif grade == 'C+':
            return 7
        elif grade == 'C':
            return 6.5
        elif grade == 'D':
            return 6
        elif grade == 'P':
            return 5.5
        else:
            return 0

    def save_sgpa_to_csv(self, reg_no, sgpa):
        # Save SGPA to a CSV file for later use in calculating CGPA
        with open('cgpa_data.csv', 'a') as f:
            f.write(f"{reg_no},{sgpa}\n")

        # Read SGPA values from csv and calculate CGPA
        try:
            df = pd.read_csv('cgpa_data.csv', header=None, names=['Register No', 'SGPA'])
            df = df[df['Register No'] == reg_no]
            if df.empty:
                return 0.0  # Return 0 if no SGPA found for the student
            cgpa = df['SGPA'].mean()  # Calculate CGPA as mean of all SGPA values
            return cgpa
        except Exception as e:
            print(f"Error calculating CGPA: {e}")
            return 0.0


    def calculate_cgpa(self, reg_no):
        sgpa_list = []
        credit_list = []
        
        # Determine starting semester based on registration number prefix
        start_semester = 1
        if reg_no.startswith('LTKR'):
            start_semester = 3
        elif reg_no.startswith('TKR'):
            start_semester = 1

        # Iterate through semesters starting from the determined start semester
        for sem in range(start_semester, int(self.semester_selection.get()[1]) + 1):
            semester_key = f"S{sem}"
            if semester_key in self.pdf_files:
                pdf_path = os.path.join(self.pdf_folder_path, self.pdf_files[semester_key])
                self.pdf_file_path = pdf_path
                self.extract_tables_and_build_dataframe()
                sgpa = self.calculate_sgpa(reg_no)
                sgpa_list.append(sgpa)

                # Extract total credits for the semester
                df_result = pd.read_csv("result.csv", encoding="utf-8")
                select_stud = df_result.loc[df_result['Register No'] == reg_no]
                if select_stud.empty:
                    return 0  # Return 0 if no data is found for the given registration number
                sel_list = select_stud.values.flatten().tolist()
                res_list = sel_list[1].split(", ")

                sub = []
                for i in res_list:
                    sub.append(i[:6])

                tot_cred = []
                df_sub_credit = pd.read_csv('sub_credit1.csv', encoding="utf-8")
                for i in sub:
                    sub_name = df_sub_credit.loc[df_sub_credit['code'] == i]
                    sub_values = sub_name.values.flatten().tolist()
                    if len(sub_values) > 2:
                        tot_cred.append(int(sub_values[2]))
                    else:
                        tot_cred.append(0)  # Handle missing data

                credit_list.append(sum(tot_cred))

        # Calculate CGPA if data is available
        if sgpa_list and credit_list:
            weighted_sgpa = [sg * cr for sg, cr in zip(sgpa_list, credit_list)]
            cgpa = sum(weighted_sgpa) / sum(credit_list) if sum(credit_list) != 0 else 0
            self.l_cgpa.config(text=f"CGPA: {cgpa:.2f}")
        else:
            self.l_cgpa.config(text="CGPA: No data available")



        

    def create_excel(self):
        if self.pdf_file_path is not None:
            # Read the CSV file containing the extracted data
            df = pd.read_csv("result.csv", encoding="utf-8")

            # Create a new column for SGPA
            sgpa_column = []
            for index, row in df.iterrows():
                reg_no = row['Register No']
                sgpa = self.calculate_sgpa(reg_no)
                sgpa_column.append(sgpa)

            df['SGPA'] = sgpa_column

            # Create a new Excel workbook
            wb = Workbook()
            ws = wb.active

            # Write the header row
            header_row = df.columns.tolist()
            ws.append(header_row)

            # Write the data rows
            for index, row in df.iterrows():
                ws.append(row.tolist())

            # Save the workbook to a file
            file_path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
            if file_path:
                wb.save(file_path)
        else:
            # Display a message if no PDF file is selected
            messagebox.showerror("Error", "No PDF file selected. Please select a PDF file first.")


if __name__ == "__main__":
    root = tk.Tk()
    app = PDFTableExtractorApp(root)
    root.mainloop()
