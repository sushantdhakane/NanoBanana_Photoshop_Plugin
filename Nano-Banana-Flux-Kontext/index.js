const { storage } = require("uxp").storage;
const APIClient = require("./libs/api-client");
const PhotoshopUtils = require("./libs/photoshop-utils");

class NanoBananaFluxKontext {
    constructor() {
        this.apiKeys = {
            gemini: null,
            flux: null
        };
        this.apiClient = null;
        this.psUtils = new PhotoshopUtils();
        this.init();
    }

    async init() {
        await this.loadApiKeys();
        this.setupEventListeners();
        this.updateUI();
    }

    async loadApiKeys() {
        try {
            const dataFolder = await storage.localFileSystem.getDataFolder();
            const settingsFile = await dataFolder.getEntry("settings.json");
            
            if (settingsFile) {
                const content = await settingsFile.read();
                this.apiKeys = JSON.parse(content);
                this.apiClient = new APIClient(this.apiKeys);
                this.updateApiStatus();
            }
        } catch (error) {
            console.log("No saved settings found");
        }
    }

    async saveApiKeys() {
        try {
            const dataFolder = await storage.localFileSystem.getDataFolder();
            const settingsFile = await dataFolder.createEntry("settings.json", { overwrite: true });
            
            await settingsFile.write(JSON.stringify(this.apiKeys, null, 2));
            this.apiClient = new APIClient(this.apiKeys);
            this.showStatus("API keys saved successfully!", "success");
        } catch (error) {
            this.showStatus("Error saving API keys: " + error.message, "error");
        }
    }

    setupEventListeners() {
        document.getElementById("saveApiKeys").addEventListener("click", () => {
            this.apiKeys.gemini = document.getElementById("geminiApiKey").value;
            this.apiKeys.flux = document.getElementById("fluxApiKey").value;
            this.saveApiKeys();
        });

        document.getElementById("modelSelect").addEventListener("change", () => {
            this.updateUI();
        });

        document.getElementById("generateBtn").addEventListener("click", () => {
            this.generateImage();
        });

        // Populate API key fields
        document.getElementById("geminiApiKey").value = this.apiKeys.gemini || "";
        document.getElementById("fluxApiKey").value = this.apiKeys.flux || "";
    }

    updateUI() {
        const model = document.getElementById("modelSelect").value;
        const isFlux = model.startsWith("flux");
        
        document.getElementById("fluxOptions").style.display = isFlux ? "block" : "none";
        this.updateApiStatus();
        
        const hasValidApiKey = isFlux ? this.apiKeys.flux : this.apiKeys.gemini;
        document.getElementById("generateBtn").disabled = !hasValidApiKey;
    }

    updateApiStatus() {
        const model = document.getElementById("modelSelect").value;
        const isFlux = model.startsWith("flux");
        const hasKey = isFlux ? this.apiKeys.flux : this.apiKeys.gemini;
        const statusElement = document.getElementById("apiStatus");
        
        statusElement.textContent = hasKey ? "Status: Ready ✓" : "Status: API Key Required ✗";
        statusElement.className = hasKey ? "status-badge ready" : "status-badge error";
    }

    async generateImage() {
        const docValidation = this.psUtils.validateDocument();
        if (!docValidation.isValid) {
            this.showStatus(docValidation.error, "error");
            return;
        }

        const prompt = document.getElementById("promptInput").value.trim();
        if (!prompt) {
            this.showStatus("Please enter a prompt.", "error");
            return;
        }

        if (!this.apiClient) {
            this.showStatus("API client not initialized. Please save API keys first.", "error");
            return;
        }

        this.showProgress(true);

        try {
            const userInput = this.getUserInput();
            const result = await this.processGeneration(userInput);
            
            if (result) {
                this.showStatus("Image generated successfully!", "success");
            }
        } catch (error) {
            this.showStatus("Error: " + error.message, "error");
        } finally {
            this.showProgress(false);
        }
    }

    getUserInput() {
        const model = document.getElementById("modelSelect").value;
        
        return {
            model: model,
            prompt: document.getElementById("promptInput").value,
            useForegroundColor: document.getElementById("useForegroundColor").checked,
            outputToNewDoc: document.getElementById("outputToNewDoc").checked,
            upscale: document.getElementById("upscale").checked,
            enableTranslation: document.getElementById("enableTranslation").checked,
            promptUpsampling: document.getElementById("promptUpsampling").checked
        };
    }

    async processGeneration(userInput) {
        const bounds = await this.psUtils.getSelectionBounds();
        if (!bounds) {
            throw new Error("Could not get selection bounds");
        }

        const imageData = await this.psUtils.captureSelection(bounds);
        const resultImage = await this.apiClient.generateImage(userInput, imageData, bounds);

        if (!resultImage) {
            throw new Error("No image received from API");
        }

        await this.psUtils.applyResultToPhotoshop(resultImage, bounds, userInput);
        return true;
    }

    showProgress(show) {
        document.getElementById("progress").classList.toggle("hidden", !show);
    }

    showStatus(message, type = "info") {
        const statusElement = document.getElementById("status");
        statusElement.textContent = message;
        statusElement.className = `status-message ${type}`;
        
        setTimeout(() => {
            statusElement.textContent = "";
            statusElement.className = "status-message";
        }, 5000);
    }
}

// Initialize the application
document.addEventListener("DOMContentLoaded", () => {
    new NanoBananaFluxKontext();
});