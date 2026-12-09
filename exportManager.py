from configManager import OUTPUT_PATH
import re, os
from datetime import datetime


def formatEmail(email):
    #formats an individual email for txt export
    out = f"""Date: {email["sentOn"]}
Sender: {email["senderName"]} <{email["senderEmail"]}>
Recipients: {", ".join(email["recipients"])}
Subject: {email["subject"]}
Body:
{email["body"]}
{'-' * 92}
"""
    return out

def generateFileName(email):
    #generates a filename based on conversation status
    if (email["isConversation"]):
        #mark file as conversation via [conversation] prefix in name
        return sanitizeFileName(f"""[conversation]_{email["conversationSender"]}_{email["conversationTopic"]}_{email["conversationDate"].replace(":", "-")}""")+".txt"
    else:
        return sanitizeFileName(f"""{email["senderName"]}_{email["subject"]}_{email["sentOn"].replace(":", "-")}""")+".txt"

def sanitizeFileName(fileName):
    #replaces invalid filename characters with underscores
    return re.sub(r'[<>:"/\\|?*]', "_", fileName)

def exportEmail(email, outputDir):
    #generates the fileName and Path for the email's txt file
    fileName = generateFileName(email)
    filePath = outputDir/fileName
    #write the email to its file
    with open(filePath, "a", encoding="utf-8") as file:
        file.write(formatEmail(email))

def createExportDir():
    folderName = datetime.now().strftime("fetch_%m-%d-%Y_%H-%M-%S-%f")
    folderPath = OUTPUT_PATH/folderName
    os.makedirs(folderPath, exist_ok=False)
    return folderPath

def exportGrabbedEmails(emails):
    outputDir = createExportDir()
    emailCounter = 0
    for e in emails:
        exportEmail(e, outputDir)
        emailCounter += 1
        for e in emails:
            print(e["entryID"], e["sentOn"], e["subject"])
            exportEmail(e, outputDir)
            emailCounter += 1
            print(f"Exported email #{emailCounter}", flush=True)
    return outputDir, emailCounter

# Testing

if(__name__ == "__main__"):
    from outlookCOM import OutlookCOM

    backend = OutlookCOM()
    accountName = backend.getMailboxes()[0]
    emails = backend.fetchConversations(accountName, ["Meagan.Sylvester@qc.cuny.edu"], "09-01-2026", "12-08-2026", includeSent=True, includeSubfolders=True)

    outputDir, emailCounter = exportGrabbedEmails(emails)

    print(f"Exported {emailCounter} emails.")
    print(f"Output directory: {outputDir}")