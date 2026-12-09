import win32com.client
from datetime import datetime, timedelta


class OutlookCOM:
    INBOX = 6
    SENT = 5
    MAIL_ITEM = 43

    def __init__(self):
        self.outlook = win32com.client.Dispatch("Outlook.Application")
        self.namespace = self.outlook.GetNamespace("MAPI")

    # Mailbox Discovery

    def getMailboxes(self):
        return [store.DisplayName for store in self.namespace.Stores]

    def getMailboxStore(self, accountName):
        for store in self.namespace.Stores:
            if(store.DisplayName == accountName):
                return store
        return None

    # Folder Traversal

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

    # Email Retrieval and Filtering

    def getMailItems(self, folder, startDate, endDate):
        startDate = datetime.strptime(startDate, "%m-%d-%Y")
        endDate = datetime.strptime(endDate, "%m-%d-%Y")

        if(startDate > endDate):
            raise ValueError("Invalid date range!")

        endDate += timedelta(days=1)
        startDate = startDate.strftime("%m/%d/%Y %I:%M %p")
        endDate = endDate.strftime("%m/%d/%Y %I:%M %p")
        filterString = f"[SentOn] >= '{startDate}' AND [SentOn] < '{endDate}'"
        filteredItems = folder.Items.Restrict(filterString)

        #lazy email extraction to minimize memory consumption
        for e in filteredItems:
            if(e.Class == self.MAIL_ITEM):
                yield e

    def matchesEmail(self, item, targetEmails):
        senderEmail = self.getSenderEmail(item)
        if(senderEmail and senderEmail.strip().lower() in targetEmails):
            return True
        return False

    def getMatchingItems(self, accountName, targetEmails, startDate, endDate, includeSent=False, includeSubfolders=False):
        targetEmails = {e.strip().lower() for e in targetEmails}
        folders = self.getFolders(accountName, includeSent, includeSubfolders)
        for folder in folders:
            for item in self.getMailItems(folder, startDate, endDate):
                if(self.matchesEmail(item, targetEmails)):
                    yield item

    # Email Data Extraction

    def extractEmailData(self, item):
        return{
            "conversationID":item.ConversationID,
            "conversationTopic":item.ConversationTopic,
            "entryID":item.EntryID,
            "subject":item.Subject,
            "senderName":item.SenderName,
            "senderEmail":self.getSenderEmail(item),
            "recipients":[self.getRecipientEmail(recipient) for recipient in item.Recipients],
            "sentOn":item.SentOn.strftime("%m-%d-%Y %H:%M:%S"),
            "body":item.Body
        }

    def getSenderEmail(self, item):
        if(item.SenderEmailType == "EX"):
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

    # Conversation Retrieval

    def getConversationItems(self, conversation, item):
        #recursive DFS traversal of the conversation tree
        if(item.Class == self.MAIL_ITEM):
            yield item
        for child in conversation.GetChildren(item):
            yield from self.getConversationItems(conversation, child)

    def getConversationEmails(self, item, storeID):
        conversation = item.GetConversation()

        #fallback if the conversation is unavailable
        if(conversation is None):
            email = self.extractEmailData(item)
            email["isConversation"] = False
            email["conversationDate"] = email["sentOn"]
            email["conversationSender"] = email["senderName"]
            yield email
            return

        processedEntries = set()
        conversationItems = []
        for root in conversation.GetRootItems():
            for message in self.getConversationItems(conversation, root):
                #prevents extraction of emails from other mailboxes
                if(message.Parent.StoreID != storeID):
                    continue
                #prevents duplicate emails within a conversation
                if(message.EntryID in processedEntries):
                    continue
                processedEntries.add(message.EntryID)
                conversationItems.append(message)
        #ensures that the original matching email is included
        if(item.EntryID not in processedEntries):
            conversationItems.append(item)
        #sorts emails from oldest to newest
        isConversation = len(conversationItems) > 1
        conversationDate = conversationItems[0].SentOn.strftime("%m-%d-%Y %H:%M:%S")
        conversationSender = conversationItems[0].SenderName

        for message in conversationItems:
            email = self.extractEmailData(message)
            email["isConversation"] = isConversation
            email["conversationDate"] = conversationDate
            email["conversationSender"] = conversationSender
            yield email

    # Public Retrieval Methods

    def fetchEmails(self, accountName, targetEmails, startDate, endDate, includeSent=False, includeSubfolders=False):
        for item in self.getMatchingItems(accountName, targetEmails, startDate, endDate, includeSent, includeSubfolders):
            yield self.extractEmailData(item)

    def fetchConversations(self, accountName, targetEmails, startDate, endDate, includeSent=False, includeSubfolders=False):
        store = self.getMailboxStore(accountName)
        if(store is None):
            raise ValueError("Mailbox not found!")

        processedConversations = set()

        for item in self.getMatchingItems(accountName, targetEmails, startDate, endDate, includeSent, includeSubfolders):

            #uses EntryID as a fallback if ConversationID is unavailable
            conversationKey = item.ConversationID or item.EntryID

            #prevents processing the same conversation multiple times
            if(conversationKey in processedConversations):
                continue

            processedConversations.add(conversationKey)
            yield from self.getConversationEmails(item, store.StoreID)


# Testing

if __name__ == "__main__":
    backend = OutlookCOM()
    accountName = backend.getMailboxes()[0]

    emails = backend.fetchConversations(accountName, ["Meagan.Sylvester@qc.cuny.edu"], "09-01-2026", "12-08-2026", includeSent=False, includeSubfolders=True)

    count = 0
    conversationIDs = set()

    for email in emails:
        count += 1
        conversationIDs.add(email["conversationID"] or email["entryID"])

    print(f"Retrieved {count} emails.")
    print(f"Retrieved {len(conversationIDs)} conversations.")
