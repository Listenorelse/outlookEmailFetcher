import win32com.client

class OutlookCOM:
    INBOX = 6
    SENT = 5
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
                primaryFolderList.extend(self.getAllSubfolders())
            return primaryFolderList
        return folders
    def getAllSubfolders(self, folder):
        folders = [folder]
        for f in folder.Folders:
            folders.extend(self.getAllSubfolders(f))
        return folders
            

if __name__ == "__main__":
    backend = OutlookCOM()
    accountName = backend.getMailboxes()[0]

    for folder in backend.getFolders(accountName, False):
        print(folder.Name, folder.Items.Count)

    print("--- Including sent ---")

    for folder in backend.getFolders(accountName, True):
        print(folder.Name, folder.Items.Count)