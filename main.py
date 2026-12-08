import configManager

config = configManager.loadConfig()

config["targetEmails"].append("test@example.com")

configManager.saveConfig(config)