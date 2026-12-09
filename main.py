import tkinter as tk
from guiManager import emailFetcherGUI
from outlookCOM import OutlookCOM

if(__name__ == "__main__"):
    backend = OutlookCOM()
    root = tk.Tk()
    gui = emailFetcherGUI(root, backend)
    root.mainloop()