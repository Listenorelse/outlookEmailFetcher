import json
from pathlib import Path

#assembles current file path and parent path into config and output paths
BASE_PATH = Path(__file__).resolve().parent
CONFIG_PATH = BASE_PATH / "config.json"
OUTPUT_PATH = BASE_PATH / "fetchedEmails"

def createConfig():
    config = {
    "accountName": "",
    "targetEmails": [],
    "startDate": "",
    "endDate": "",
    "includeSent": True,
    "includeSubfolders": False
    }
    with open(CONFIG_PATH, "x", encoding="utf-8") as configFile:
        json.dump(config, configFile, indent = 4)


def loadConfig():
    if not CONFIG_PATH.exists():
        createConfig()
    with open(CONFIG_PATH, "r", encoding="utf-8") as configFile:
        configSettings = json.load(configFile)
    return configSettings

def saveConfig(config):
    #w mode in with open automatically creates a new file if the given path doesn't exist
    with open(CONFIG_PATH, "w", encoding="utf-8") as configFile:
        json.dump(config, configFile, indent = 4)