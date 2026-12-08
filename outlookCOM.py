import win32com.client
from datetime import datetime, timedelta


class OutlookCOM:
    INBOX = 6
    SENT = 5
    MAIL_ITEM = 43
    def __init__(self):
        self.outlook = win32com.client.Dispatch("Outlook.Application")
        self.namespace = self.outlook.GetNamespace("MAPI")

    def getMailboxes(self):
        return [store.DisplayName for store in self.namespace.Stores]
    
    def getMailboxStore(self, accountName):
        for store in self.namespace.Stores:
            if(store.DisplayName == accountName):
                return store
        return None
    
    def getFolders(self, accountName, includeSent=False, includeSubfolders=False):
        #method raises ValueError if mailbox doesn't exist
        store = self.getMailboxStore(accountName)
        if(store is None):
           raise ValueError("Mailbox not found!")
        folders = [store.GetDefaultFolder(self.INBOX)]
        if(includeSent):
            folders.append(store.GetDefaultFolder(self.SENT))
        if(includeSubfolders):
            primaryFolderList = []
            for folder in folders:
                primaryFolderList.extend(self.getAllSubfolders(folder))
            return primaryFolderList
        return folders
    
    def getAllSubfolders(self, folder):
        folders = [folder]
        for f in folder.Folders:
            folders.extend(self.getAllSubfolders(f))
        return folders
    
    def getMailItems(self, folder, startDate, endDate):
        startDate = datetime.strptime(startDate, "%m-%d-%Y")
        endDate = datetime.strptime(endDate, "%m-%d-%Y") + timedelta(days=1)
        startDate = startDate.strftime("%m/%d/%Y %I:%M %p")
        endDate = endDate.strftime("%m/%d/%Y %I:%M %p")
        filterString = f"[SentOn] >= '{startDate}' AND [SentOn] < '{endDate}'"
        filteredItems = folder.Items.Restrict(filterString)
        #lazy email extraction that mostly guarantees the program won't explode as 
        #previous implementation potentially required ridiculous amounts of memory
        for e in filteredItems:
            if(e.Class == self.MAIL_ITEM):
                yield e

    def extractEmailData(self, item):
        return{
            "subject":item.Subject,
            "senderName":item.SenderName,
            "senderEmail":self.getSenderEmail(item),
            "recipients":[self.getRecipientEmail(recipient) for recipient in item.Recipients],
            "sentOn":item.SentOn.strftime("%m-%d-%Y %H:%M:%S"),
            "body":item.Body
        }

    def matchesEmail(self, item, targetEmails):
        senderEmail = self.getSenderEmail(item)
        if(senderEmail and senderEmail.strip().lower() in targetEmails):
            return True
        return False

    def getSenderEmail(self, item):
        if(item.SenderEmailType=="EX"):
            if(item.Sender):
                exchangeUser = item.Sender.GetExchangeUser()
                if(exchangeUser and exchangeUser.PrimarySmtpAddress):
                    return exchangeUser.PrimarySmtpAddress
        return item.SenderEmailAddress
    
    def getRecipientEmail(self, item):
        recipientAddress = item.AddressEntry
        if(recipientAddress):
           if(recipientAddress.Type == "EX"):
                exchangeUser = recipientAddress.GetExchangeUser()
                if(exchangeUser and exchangeUser.PrimarySmtpAddress):
                    return exchangeUser.PrimarySmtpAddress
        return item.Address

if __name__ == "__main__":
    backend = OutlookCOM()
    accountName = backend.getMailboxes()[0]

    for folder in backend.getFolders(accountName, False):
        print(folder.Name, folder.Items.Count)

    print("--- Including sent ---")

    for folder in backend.getFolders(accountName, True):
        print(folder.Name, folder.Items.Count)