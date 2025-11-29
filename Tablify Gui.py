'''
# pdf_folder_gui.py
import tkinter as tk
from tkinter import filedialog, messagebox

def select_pdf_folder():
    """Open a folder dialog and return the selected path."""
    root = tk.Tk()
    root.withdraw()  # Hide the main window

    folder_selected = filedialog.askdirectory(title="Select Folder Containing PDFs")
    
    if not folder_selected:
        messagebox.showwarning("No Folder Selected", "You must select a folder containing PDFs.")
        return None

    return folder_selected

if __name__ == "__main__":
    path = select_pdf_folder()
    if path:
        print("Selected Folder:", path)
    else:
        print("No folder selected.")
'''






# pdf_folder_gui.py  without multiprocessing 
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
import threading

class PDFExtractorGUI:
    def __init__(self, master, start_extraction_callback):
        self.master = master
        self.start_extraction_callback = start_extraction_callback
        master.title("PDF Parts List Extractor")
        master.geometry("800x600")
        master.resizable(False, False)

        # Canvas to hold widgets
        self.canvas = tk.Canvas(master, width=800, height=600)
        self.canvas.pack(fill="both", expand=True)

        # Button to select folder
        self.select_button = tk.Button(master, text="Select PDF Folder", command=self.select_folder,
                                       font=("Arial", 12, "bold"), bg="#4CAF50", fg="white")
        self.canvas.create_window(300, 20, anchor="nw", window=self.select_button)

        # Scrollable text box for logs
        self.log_box = scrolledtext.ScrolledText(master, width=90, height=25, font=("Arial", 10))
        self.canvas.create_window(20, 70, anchor="nw", window=self.log_box)

        # Done button (hidden initially)
        self.done_button = tk.Button(master, text="Done", command=self.master.destroy,
                                     font=("Arial", 12, "bold"), bg="#FF5722", fg="white")
        self.done_button_window = None

        self.pdf_folder = None

    def select_folder(self):
        folder_selected = filedialog.askdirectory(title="Select Folder Containing PDFs")
        if not folder_selected:
            messagebox.showwarning("No Folder Selected", "You must select a folder containing PDFs.")
            return

        self.pdf_folder = folder_selected
        self.log_box.insert(tk.END, f"[INFO] Selected Folder: {self.pdf_folder}\n")
        self.log_box.see(tk.END)

        # Disable select button while processing
        self.select_button.config(state="disabled")

        # Start extraction in a separate thread
        threading.Thread(target=self.run_extraction, daemon=True).start()

    def run_extraction(self):
        # Run the extraction callback
        self.start_extraction_callback(self.pdf_folder, self.log_box)

        # After extraction complete, show Done button
        self.done_button_window = self.canvas.create_window(350, 550, anchor="nw", window=self.done_button)
        self.log_box.insert(tk.END, "\n[INFO] Extraction Completed. Click 'Done' to exit.\n")
        self.log_box.see(tk.END)


def select_pdf_folder(start_extraction_callback):
    """Start GUI and run extraction callback after folder selection."""
    root = tk.Tk()
    app = PDFExtractorGUI(root, start_extraction_callback)
    root.mainloop()



