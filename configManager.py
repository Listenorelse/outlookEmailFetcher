import json, sys
from pathlib import Path

#assembles current file path and parent path into config and output paths
BASE_PATH = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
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
    tempPath = CONFIG_PATH.with_suffix(".tmp")
    with open(tempPath, "w", encoding="utf-8") as configFile:
        json.dump(config, configFile, indent=4)
    tempPath.replace(CONFIG_PATH)