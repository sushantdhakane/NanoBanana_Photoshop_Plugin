/**
 * API Client for AI Image Generation Services
 * Handles Gemini and Flux Kontext API calls
 */

const { network } = require("uxp").storage;

class APIClient {
    constructor(apiKeys) {
        this.apiKeys = apiKeys;
    }

    /**
     * Generate image using the selected AI service
     */
    async generateImage(userInput, imageData, bounds) {
        try {
            if (userInput.model === "gemini") {
                return await this.callGeminiAPI(userInput.prompt, imageData);
            } else {
                return await this.callFluxKontextAPI(
                    userInput.prompt, 
                    userInput.model, 
                    imageData, 
                    userInput, 
                    bounds
                );
            }
        } catch (error) {
            throw new Error(`API Generation failed: ${error.message}`);
        }
    }

    /**
     * Call Google Gemini API
     */
    async callGeminiAPI(prompt, imageData) {
        if (!this.apiKeys.gemini) {
            throw new Error("Gemini API key not configured");
        }

        const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image-preview:generateContent?key=${this.apiKeys.gemini}`;
        
        const requestData = {
            contents: [{
                parts: [
                    { text: prompt }
                ]
            }]
        };

        // Add image data if provided
        if (imageData) {
            requestData.contents[0].parts.push({
                inlineData: {
                    mimeType: "image/png",
                    data: imageData
                }
            });
        }

        const response = await network.fetch(url, {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify(requestData)
        });

        if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`Gemini API error (${response.status}): ${errorText}`);
        }

        const data = await response.json();
        
        // Extract image data from response
        if (data.candidates && data.candidates[0] && data.candidates[0].content) {
            const content = data.candidates[0].content;
            for (const part of content.parts) {
                if (part.inlineData) {
                    return part.inlineData.data;
                }
            }
        }

        throw new Error("No image data found in Gemini response");
    }

    /**
     * Call Flux Kontext API
     */
    async callFluxKontextAPI(prompt, model, imageData, options, bounds) {
        if (!this.apiKeys.flux) {
            throw new Error("Flux Kontext API key not configured");
        }

        const url = "https://api.kie.ai/api/v1/flux/kontext/generate";
        const aspectRatio = this.calculateAspectRatio(bounds.width, bounds.height);

        const requestData = {
            prompt: prompt,
            aspectRatio: aspectRatio,
            model: model === "flux-pro" ? "flux-kontext-pro" : "flux-kontext-max",
            enableTranslation: options.enableTranslation,
            promptUpsampling: options.promptUpsampling,
            outputFormat: "png"
        };

        // Add image data for image-to-image generation
        if (imageData) {
            requestData.inputImage = "data:image/png;base64," + imageData;
        }

        const response = await network.fetch(url, {
            method: "POST",
            headers: {
                "Content-Type": "application/json",
                "Authorization": `Bearer ${this.apiKeys.flux}`
            },
            body: JSON.stringify(requestData)
        });

        if (!response.ok) {
            const errorText = await response.text();
            throw new Error(`Flux Kontext API error (${response.status}): ${errorText}`);
        }

        const data = await response.json();
        
        if (data.code === 200 && data.data && data.data.taskId) {
            return await this.pollFluxKontextTask(data.data.taskId);
        } else {
            throw new Error(`Flux Kontext API error: ${data.msg || "Unknown error"}`);
        }
    }

    /**
     * Poll Flux Kontext task status until completion
     */
    async pollFluxKontextTask(taskId, maxWaitTime = 120) {
        const startTime = Date.now();
        let waitTime = 0;

        while (waitTime < maxWaitTime) {
            await this.sleep(5000); // Wait 5 seconds between polls
            waitTime += 5;

            try {
                const statusUrl = `https://api.kie.ai/api/v1/flux/kontext/record-info?taskId=${taskId}`;
                const response = await network.fetch(statusUrl, {
                    headers: {
                        "Authorization": `Bearer ${this.apiKeys.flux}`
                    }
                });

                if (!response.ok) continue;

                const data = await response.json();
                
                if (data.code === 200 && data.data) {
                    const successFlag = data.data.successFlag;
                    
                    if (successFlag === 0) {
                        // Still processing
                        continue;
                    } else if (successFlag === 1) {
                        // Success - download the image
                        if (data.data.response && data.data.response.resultImageUrl) {
                            return await this.downloadImage(data.data.response.resultImageUrl);
                        }
                    } else if (successFlag === 2 || successFlag === 3) {
                        throw new Error(`Generation failed: ${data.data.errorMessage || "Unknown error"}`);
                    }
                }
            } catch (error) {
                // Continue polling on network errors
                console.log("Polling error, continuing:", error.message);
            }
        }

        throw new Error(`Flux Kontext generation timeout after ${maxWaitTime} seconds`);
    }

    /**
     * Download image from URL and convert to base64
     */
    async downloadImage(url) {
        try {
            const response = await network.fetch(url);
            if (!response.ok) {
                throw new Error(`Download failed: ${response.statusText}`);
            }

            const blob = await response.blob();
            return await this.blobToBase64(blob);
        } catch (error) {
            throw new Error(`Image download failed: ${error.message}`);
        }
    }

    /**
     * Convert blob to base64 string
     */
    async blobToBase64(blob) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onloadend = () => {
                // Remove data:image/png;base64, prefix
                const base64 = reader.result.split(',')[1];
                resolve(base64);
            };
            reader.onerror = reject;
            reader.readAsDataURL(blob);
        });
    }

    /**
     * Calculate aspect ratio from width and height
     */
    calculateAspectRatio(width, height) {
        const gcd = (a, b) => b === 0 ? a : gcd(b, a % b);
        const divisor = gcd(Math.round(width), Math.round(height));
        return `${Math.round(width / divisor)}:${Math.round(height / divisor)}`;
    }

    /**
     * Utility sleep function
     */
    sleep(ms) {
        return new Promise(resolve => setTimeout(resolve, ms));
    }

    /**
     * Validate API keys
     */
    validateApiKeys() {
        const errors = [];
        
        if (!this.apiKeys.gemini || this.apiKeys.gemini.trim() === '') {
            errors.push("Gemini API key is required");
        } else if (!this.apiKeys.gemini.startsWith('AIza')) {
            errors.push("Gemini API key should start with 'AIza'");
        }

        if (!this.apiKeys.flux || this.apiKeys.flux.trim() === '') {
            errors.push("Flux Kontext API key is required");
        }

        return {
            isValid: errors.length === 0,
            errors: errors
        };
    }

    /**
     * Test API connectivity
     */
    async testConnection(apiType) {
        try {
            if (apiType === 'gemini') {
                // Simple validation request for Gemini
                const testUrl = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-image-preview?key=${this.apiKeys.gemini}`;
                const response = await network.fetch(testUrl);
                return response.ok;
            } else {
                // Simple validation for Flux Kontext
                const testUrl = "https://api.kie.ai/api/v1/flux/models";
                const response = await network.fetch(testUrl, {
                    headers: {
                        "Authorization": `Bearer ${this.apiKeys.flux}`
                    }
                });
                return response.ok;
            }
        } catch (error) {
            return false;
        }
    }
}

module.exports = APIClient;