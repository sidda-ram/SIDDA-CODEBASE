import pdfplumber
import pandas as pd
import openpyxl
import tkinter as tk
from tkinter import filedialog, messagebox

class Application(tk.Frame):
    def __init__(self, master=None):
        super().__init__(master, bg='#000000') # set Application frame's background to black too
        self.master = master
        self.master.geometry('300x200')  # Window size
        self.master.resizable(False, False)  # Makes window non-resizable
        self.pack()
        self.input_pdf_path = None
        self.output_dir = None
        self.pdf_selected = False
        self.outputdir_selected = False
        # Buttons are placed in the middle
        self.place(anchor="c", relx=.5, rely=.5)

        self.create_widgets()

    def create_widgets(self):
        self.select_pdf = tk.Button(self, width=20, text="Select PDF", command=self.load_pdf, bg="#FFC000", font=("Calibri", 8, "bold"))
        self.select_pdf.pack(side="top", pady=5)

        self.select_output = tk.Button(self, width=20, text="Select Output Folder", command=self.select_output_dir, bg="#FFC000", font=("Calibri", 8, "bold"))
        self.select_output.pack(side="top", pady=5)

        self.run = tk.Button(self, width=20, text="Process", command=self.process_pdf, bg="#FFC000", font=("Calibri", 8, "bold"))
        self.run.pack(side="top", pady=5)

    def load_pdf(self):
        self.input_pdf_path = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if self.input_pdf_path:
            self.pdf_selected = True
            self.select_pdf.config(fg='green')
        else:
            self.select_pdf.config(fg='red')

    def select_output_dir(self):
        self.output_dir = filedialog.askdirectory()
        if self.output_dir:
            self.outputdir_selected = True
            self.select_output.config(fg='green')
        else:
            self.select_output.config(fg='red')

        if self.output_dir:
            self.temp_file = self.output_dir + "/temp_output.xlsx"

    def process_pdf(self):
        if not self.input_pdf_path:
            messagebox.showerror("Error", "No input file selected")
            return
        if not self.output_dir:
            messagebox.showerror("Error", "No output directory selected")
            return

        with pdfplumber.open(self.input_pdf_path) as pdf:
            wb = openpyxl.Workbook()
            ws = wb.worksheets[0]

            for page_number in range(len(pdf.pages)):
                page = pdf.pages[page_number]
                data_row = []
                areas_of_interest = [
                    ((51, 123), (83, 141)),  # first area
                    ((24, 819), (87, 838)),  # second area
                ]

                for area in areas_of_interest:
                    left_upper_corner, right_lower_corner = area
                    cropped_page = page.crop((left_upper_corner[0], left_upper_corner[1], right_lower_corner[0], right_lower_corner[1]))
                    text = cropped_page.extract_text()
                    data_row.append(text)
                ws.append([";".join(data_row)])
            wb.save(self.temp_file)

            if not self.temp_file:
                messagebox.showerror("Error", "No temporary output file defined")
                return 

        df = pd.read_excel(self.temp_file, names=["Extracted Content"])
        df = df.drop_duplicates()
        df.to_excel(self.temp_file, index=False)

        messagebox.showinfo("Info", "Process completed successfully")
        self.master.destroy()

root = tk.Tk()
root.title("Extract PDF Text")  # Set window title
root.configure(bg='#000000')  # Set main window background to black
app = Application(master=root)
app.mainloop()
