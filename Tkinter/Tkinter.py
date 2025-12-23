"""
------------------------------------------------------------
 Script Name:        Crypto_Excel_Generator.py

 Description:        This script provides a graphical user
                     interface (GUI) application that allows
                     users to generate an Excel file containing
                     cryptocurrency market data. The user selects
                     a text or CSV file with cryptocurrency IDs,
                     chooses a save location, and the script
                     fetches real-time data from the CoinGecko API.
                     The collected data is saved as an Excel file.

 Author:             Razo Bazeyan
 Created On:         17.09.2025
 Last Modified:      25.09.2025

 Version:            1.0
 Python Version:     3.x

 Usage:
     python Crypto_Excel_Generator.py

 Dependencies:
     - tkinter
     - requests
     - openpyxl
     - os

 Notes:
     - Input file should contain one cryptocurrency ID per line.
     - Data is retrieved in USD.
     - Default save location is the user's Downloads folder.
     - Internet connection is required for API requests.
------------------------------------------------------------
"""

import tkinter as tk
from tkinter import filedialog, messagebox
import requests
from openpyxl import Workbook
import os

file_path = ""
save_folder = os.path.join(os.path.expanduser("~"), "Downloads")  



def choose_file():
    global file_path
    file_path = filedialog.askopenfilename(
        title="Select file with crypto IDs",
        filetypes=[("Text files", "*.txt"), ("CSV files", "*.csv")]
    )
    if file_path:
        lbl_file.config(text="File selected")

def choose_folder():
    global save_folder
    save_folder = filedialog.askdirectory()
    if save_folder:
        lbl_folder.config(text="Folder selected")

def generate_excel():
    if not file_path:
        messagebox.showerror("Error", "Select a file first!")
        return

    filename = entry_name.get().strip()
    if not filename:
        messagebox.showerror("Error", "Enter a file name!")
        return

    
    with open(file_path, "r") as f:
        symbols = [s.strip() for s in f.readlines()]

    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Symbol", "Price", "Market Cap", "Volume", "24h Change"])

    for sym in symbols:
        url = "https://api.coingecko.com/api/v3/coins/markets"
        params = {"vs_currency": "usd", "ids": sym.lower()}  
        try:
            r = requests.get(url, params=params)
            data = r.json()
        except:
            data = []

        if isinstance(data, list) and data:
            coin = data[0]
            ws.append([
                coin.get("name"),
                coin.get("symbol"),
                coin.get("current_price"),
                coin.get("market_cap"),
                coin.get("total_volume"),
                coin.get("price_change_percentage_24h")
            ])
        else:
            ws.append([sym, "Not found", "", "", "", ""])


    save_path = os.path.join(save_folder, filename + ".xlsx")
    wb.save(save_path)

    messagebox.showinfo("Success", f"File saved:\n{save_path}")


root = tk.Tk()
root.title("Crypto Excel Generator")
root.geometry("400x260")


btn_file = tk.Button(root, text="Select Crypto File", command=choose_file,bg="black",fg="white")
btn_file.pack(pady=5)
lbl_file = tk.Label(root, text="No file selected")
lbl_file.pack()


btn_folder = tk.Button(root, text="Choose Save Folder", command=choose_folder,bg="orange",fg="white")
btn_folder.pack(pady=5)
lbl_folder = tk.Label(root, text=f"Default: Downloads")
lbl_folder.pack()


entry_name = tk.Entry(root, width=30)
entry_name.insert(0, "crypto_data")
entry_name.pack(pady=10)


btn_generate = tk.Button(root, text="Generate Excel", command=generate_excel,bg="green",fg="white")
btn_generate.pack(pady=10)

root.mainloop()



