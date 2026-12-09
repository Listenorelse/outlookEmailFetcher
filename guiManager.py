import tkinter as tk
from tkinter import ttk
from tkcalendar import DateEntry as de
import re, os, configManager
from exportManager import exportGrabbedEmails

class emailFetcherGUI:
    numColumns = 5
    numRows = 20
    def __init__(self, root, backend):
        self.root = root
        self.backend = backend
        self.root.title("Email Fetcher")
        self.root.geometry("600x500")
        self.root.minsize(600,400)
        self.root.maxsize(1200,800)
        self.root.resizable(True, True)
        frm = ttk.Frame(root, padding=10)

        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)

        frm.grid(row=0, column=0, sticky="nsew")
        for i in range(self.numColumns):
            frm.columnconfigure(i, weight=1)

        #warning text
        ttk.Label(frm, text="Warning: You must be logged into an account in Outlook for this program to work correctly!").grid(row=0, column=0, columnspan=self.numColumns, sticky = "w")

        #email entry box
        self.emailEntry = ttk.Entry(frm)
        self.emailEntry.grid(row=3, column=0, columnspan=3, sticky="ew", padx=10, pady=5, ipady=4)
        self.emailEntry.bind("<Return>", self.addEmail)

        #add email to list button
        frm.columnconfigure(3, weight=0)
        frm.columnconfigure(4, weight=0)
        frm.rowconfigure(4, weight=1)
        ttk.Button(frm, text="Add", command=self.addEmail).grid(row = 3,column = 3)

        #remove email from list button
        ttk.Button(frm, text="Remove", command=self.removeEmail).grid(row=3, column=4)

        #email list frame
        frmEmailList = ttk.Frame(frm)
        frmEmailList.columnconfigure(0, weight=1)
        frmEmailList.rowconfigure(0, weight=1)
        frmEmailList.grid(row=4, column=0, columnspan=self.numColumns, sticky="nsew",  pady=(0, 10))
        self.emailList = tk.Listbox(frmEmailList, height=6)
        self.emailList.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(frmEmailList, orient="vertical", command=self.emailList.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.emailList.configure(yscrollcommand=scrollbar.set)

        #options frame
        frmSettings = ttk.Frame(frm)
        frmSettings.grid(row=5, column=0, columnspan=self.numColumns, sticky="ew", pady=0)
        for i in range(3):
            frmSettings.columnconfigure(i, weight=1)
            #mailbox label
        ttk.Label(frmSettings, text = "Mailbox").grid(row=0, column=0, sticky="w")
            #select mailbox gotten from api
        self.mailboxSelect = ttk.Combobox(frmSettings, values=backend.getMailboxes(),state="readonly")
        self.mailboxSelect.grid(row=1, column=0, sticky="ew")
        if(self.mailboxSelect["values"]):
            self.mailboxSelect.current(0)
            #start date label
        ttk.Label(frmSettings, text="Start date").grid(row=0, column=1, sticky="w")
            #select start date
        self.startDateEntry = de(frmSettings, date_pattern="mm-dd-yyyy", state="normal")
        self.startDateEntry.grid(row=1, column=1, sticky="ew")
        self.startDateEntry._calendar.unbind("<FocusOut>")
            #end date label
        ttk.Label(frmSettings, text="End date").grid(row=0, column=2, sticky="w")
            #select end date
        self.endDateEntry = de(frmSettings, date_pattern="mm-dd-yyyy", state="normal")
        self.endDateEntry.grid(row=1, column=2, sticky="ew")
        self.endDateEntry._calendar.unbind("<FocusOut>")

        #sent and subfolders
        frmChecks = ttk.Frame(frm)
        frmChecks.grid(row=6, column=0, columnspan=self.numColumns, sticky="ew", pady=0)
        self.includeSent = tk.BooleanVar(value=True)
        self.includeSubfolders = tk.BooleanVar(value=False)
        self.includeSentCheck = ttk.Checkbutton(frmChecks, text="Include sent emails?", variable=self.includeSent)
        self.includeSentCheck.grid(row=0, column=0)
        self.includeSubfoldersCheck = ttk.Checkbutton(frmChecks, text="Include subfolders?", variable=self.includeSubfolders)
        self.includeSubfoldersCheck.grid(row=0, column=1)
                
        #fetch button
        ttk.Button(frm, text="Fetch", command=self.fetchEmails).grid(row = 10, column=0, columnspan=self.numColumns, sticky = "s")

        self.status = tk.StringVar(value="Ready")

        ttk.Label(frm, textvariable=self.status).grid(row=11, column=0, columnspan=self.numColumns, sticky="w")
        self.loadSettings()

        self.mailboxSelect.bind("<<ComboboxSelected>>", self.saveSettings)
        self.startDateEntry.bind("<<DateEntrySelected>>", self.saveSettings)
        self.endDateEntry.bind("<<DateEntrySelected>>", self.saveSettings)

        #autosave checkbox changes
        self.includeSentCheck.configure(command=self.saveSettings)
        self.includeSubfoldersCheck.configure(command=self.saveSettings)

        self.startDateEntry.bind("<FocusOut>", self.saveSettings, add="+")
        self.endDateEntry.bind("<FocusOut>", self.saveSettings, add="+")
        #end const

    def addEmail(self, event=None):
        email = self.emailEntry.get().strip()
        if not self.isValidEmail(email):
            self.status.set("Invalid email address!")
            return
        if email.lower() in [e.lower() for e in self.emailList.get(0, tk.END)]:
            self.status.set("Email already exists!")
            return
        self.emailList.insert(tk.END, email)
        self.emailEntry.delete(0, tk.END)
        self.emailEntry.focus_set()
        self.saveSettings()

    def removeEmail(self):
        sel = self.emailList.curselection()
        if not sel:
            self.status.set("No email selected!")
            return
        self.emailList.delete(sel[0])
        self.saveSettings()
        self.status.set("Email removed successfully.")

    def loadSettings(self):
        self.config = configManager.loadConfig()
        self.emailList.delete(0, tk.END)
        for email in self.config["targetEmails"]:
            self.emailList.insert(tk.END, email)
        if self.config["accountName"]:
            self.mailboxSelect.set(self.config["accountName"])
        self.includeSent.set(self.config["includeSent"])
        self.includeSubfolders.set(self.config["includeSubfolders"])
        if self.config["startDate"]:
            self.startDateEntry.set_date(self.config["startDate"])
        if self.config["endDate"]:
            self.endDateEntry.set_date(self.config["endDate"])

    def saveSettings(self, event=None):
        self.config["targetEmails"] = list(self.emailList.get(0, tk.END))
        self.config["accountName"] = self.mailboxSelect.get()
        self.config["startDate"] = self.startDateEntry.get()
        self.config["endDate"] = self.endDateEntry.get()
        self.config["includeSent"] = self.includeSent.get()
        self.config["includeSubfolders"] = self.includeSubfolders.get()
        configManager.saveConfig(self.config)

    def isValidDateRange(self):
        return (
            self.startDateEntry.get_date()
            <= self.endDateEntry.get_date()
        )
    
    def isValidEmail(self, email):
        pattern = r"[^@\s]+@[^@\s]+\.[^@\s]+"
        return re.fullmatch(pattern, email) is not None

    def fetchEmails(self):
        #validates user input
        if(self.emailList.size() == 0):
            self.status.set("No target emails specified!")
            return

        if(not self.mailboxSelect.get()):
            self.status.set("No mailbox selected!")
            return

        if(not self.isValidDateRange()):
            self.status.set("Invalid date range!")
            return

        #saves and retrieves current settings
        self.saveSettings()
        config = self.config

        #updates the status label
        self.status.set("Fetching emails...")
        self.root.update_idletasks()

        #retrieves the email generator from the backend
        emails = self.backend.fetchConversations(config["accountName"], config["targetEmails"], config["startDate"], config["endDate"], includeSent=config["includeSent"], includeSubfolders=config["includeSubfolders"])

        #exports the retrieved emails
        outputDir, emailCounter = exportGrabbedEmails(emails)

        #updates the status label with the results
        self.status.set(f"Successfully exported {emailCounter} emails.")

        #opens the output directory in file explorer
        os.startfile(outputDir)