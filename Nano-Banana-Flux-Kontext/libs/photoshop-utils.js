/**
 * Photoshop Utilities for UXP Plugin
 * Handles document operations, selections, and image processing
 */

const photoshop = require("photoshop");
const app = photoshop.app;
const { storage } = require("uxp").storage;

class PhotoshopUtils {
    constructor() {
        this.originalRulerUnits = null;
    }

    /**
     * Save current Photoshop preferences
     */
    async savePreferences() {
        try {
            this.originalRulerUnits = app.preferences.rulerUnits;
            app.preferences.rulerUnits = photoshop.Units.PIXELS;
        } catch (error) {
            console.warn("Could not save preferences:", error.message);
        }
    }

    /**
     * Restore original Photoshop preferences
     */
    async restorePreferences() {
        try {
            if (this.originalRulerUnits !== null) {
                app.preferences.rulerUnits = this.originalRulerUnits;
            }
        } catch (error) {
            console.warn("Could not restore preferences:", error.message);
        }
    }

    /**
     * Get selection bounds or use entire document
     */
    async getSelectionBounds() {
        if (!app.activeDocument) {
            throw new Error("No active document");
        }

        await this.savePreferences();

        try {
            const doc = app.activeDocument;
            let bounds;

            // Try to get selection bounds
            try {
                bounds = doc.selection.bounds;
                if (bounds) {
                    return {
                        left: bounds.left.value,
                        top: bounds.top.value,
                        right: bounds.right.value,
                        bottom: bounds.bottom.value,
                        width: Math.max(1, Math.abs(bounds.right.value - bounds.left.value)),
                        height: Math.max(1, Math.abs(bounds.bottom.value - bounds.top.value))
                    };
                }
            } catch (e) {
                // No selection exists
            }

            // Use active layer bounds
            try {
                const layer = doc.activeLayer;
                if (layer && layer.bounds) {
                    bounds = layer.bounds;
                    return {
                        left: bounds.left.value,
                        top: bounds.top.value,
                        right: bounds.right.value,
                        bottom: bounds.bottom.value,
                        width: Math.max(1, Math.abs(bounds.right.value - bounds.left.value)),
                        height: Math.max(1, Math.abs(bounds.bottom.value - bounds.top.value))
                    };
                }
            } catch (e) {
                // Layer bounds not available
            }

            // Fallback to entire document
            return {
                left: 0,
                top: 0,
                right: doc.width.value,
                bottom: doc.height.value,
                width: Math.max(1, doc.width.value),
                height: Math.max(1, doc.height.value)
            };

        } finally {
            await this.restorePreferences();
        }
    }

    /**
     * Capture current selection as base64 image
     */
    async captureSelection(bounds) {
        if (!app.activeDocument) {
            throw new Error("No active document");
        }

        await this.savePreferences();

        try {
            const doc = app.activeDocument;
            
            // Ensure we have a selection
            await this.ensureSelection(bounds);
            
            // Copy selection to clipboard
            doc.selection.copy();
            
            // Create temporary document
            const tempDoc = await this.createTemporaryDocument(bounds);
            
            // Paste and save
            tempDoc.paste();
            
            // Export as base64
            const imageData = await this.exportDocumentAsBase64(tempDoc);
            
            // Close temporary document
            tempDoc.close(photoshop.SaveOptions.DONOTSAVECHANGES);
            
            return imageData;

        } finally {
            await this.restorePreferences();
        }
    }

    /**
     * Ensure there's an active selection
     */
    async ensureSelection(bounds) {
        const doc = app.activeDocument;
        
        try {
            // Check if selection exists
            const selectionBounds = doc.selection.bounds;
            if (selectionBounds) return;
        } catch (e) {
            // No selection - create one
            const selectionRegion = [
                { x: bounds.left, y: bounds.top },
                { x: bounds.right, y: bounds.top },
                { x: bounds.right, y: bounds.bottom },
                { x: bounds.left, y: bounds.bottom }
            ];
            
            doc.selection.select(selectionRegion);
        }
    }

    /**
     * Create temporary document for processing
     */
    async createTemporaryDocument(bounds) {
        const width = Math.max(1, Math.round(bounds.width));
        const height = Math.max(1, Math.round(bounds.height));
        const resolution = Math.max(1, app.activeDocument.resolution);

        return await app.documents.add(
            width,
            height,
            resolution,
            "TempSelection",
            photoshop.NewDocumentMode.RGB,
            photoshop.DocumentFill.TRANSPARENT
        );
    }

    /**
     * Export document as base64 PNG
     */
    async exportDocumentAsBase64(doc) {
        const tempFolder = await storage.localFileSystem.getTemporaryFolder();
        const tempFile = await tempFolder.createEntry("temp_export.png", { overwrite: true });
        
        // Save as PNG
        const pngOptions = new photoshop.PNGSaveOptions();
        pngOptions.PNG8 = false;
        
        await doc.saveAs(tempFile, pngOptions, true);
        
        // Read file and convert to base64
        const fileData = await tempFile.read({ format: storage.formats.binary });
        const base64Data = this.arrayBufferToBase64(fileData);
        
        // Clean up
        await tempFile.delete();
        
        return base64Data;
    }

    /**
     * Apply generated image to Photoshop
     */
    async applyResultToPhotoshop(imageData, bounds, userInput) {
        if (!imageData) {
            throw new Error("No image data to apply");
        }

        await this.savePreferences();

        try {
            // Create temporary file from base64
            const tempFile = await this.base64ToTempFile(imageData, "generated_image.png");
            
            // Open generated image
            const generatedDoc = await app.open(tempFile);
            
            // Upscale if requested
            if (userInput.upscale) {
                const newWidth = Math.max(1, Math.round(bounds.width * 2));
                const newHeight = Math.max(1, Math.round(bounds.height * 2));
                
                generatedDoc.resizeImage(
                    newWidth,
                    newHeight,
                    generatedDoc.resolution,
                    photoshop.ResampleMethod.BICUBIC
                );
            }
            
            // Copy to clipboard
            generatedDoc.selection.selectAll();
            generatedDoc.selection.copy();
            generatedDoc.close(photoshop.SaveOptions.DONOTSAVECHANGES);
            
            // Paste into target
            if (userInput.outputToNewDoc) {
                await this.pasteToNewDocument(bounds);
            } else {
                await this.pasteToCurrentDocument();
            }
            
            // Clean up
            await tempFile.delete();

        } finally {
            await this.restorePreferences();
        }
    }

    /**
     * Paste image to new document
     */
    async pasteToNewDocument(bounds) {
        const width = Math.max(1, Math.round(bounds.width));
        const height = Math.max(1, Math.round(bounds.height));
        const resolution = Math.max(1, app.activeDocument.resolution);

        const newDoc = await app.documents.add(
            width,
            height,
            resolution,
            "AI Generated Image",
            photoshop.NewDocumentMode.RGB
        );
        
        newDoc.paste();
    }

    /**
     * Paste image to current document
     */
    async pasteToCurrentDocument() {
        const doc = app.activeDocument;
        doc.paste();
    }

    /**
     * Convert base64 to temporary file
     */
    async base64ToTempFile(base64Data, filename) {
        const binaryData = this.base64ToArrayBuffer(base64Data);
        const tempFolder = await storage.localFileSystem.getTemporaryFolder();
        const tempFile = await tempFolder.createEntry(filename, { overwrite: true });
        
        await tempFile.write(binaryData, { format: storage.formats.binary });
        return tempFile;
    }

    /**
     * Utility: Convert ArrayBuffer to base64
     */
    arrayBufferToBase64(buffer) {
        let binary = '';
        const bytes = new Uint8Array(buffer);
        const len = bytes.byteLength;
        
        for (let i = 0; i < len; i++) {
            binary += String.fromCharCode(bytes[i]);
        }
        
        return btoa(binary);
    }

    /**
     * Utility: Convert base64 to ArrayBuffer
     */
    base64ToArrayBuffer(base64) {
        const binaryString = atob(base64);
        const len = binaryString.length;
        const bytes = new Uint8Array(len);
        
        for (let i = 0; i < len; i++) {
            bytes[i] = binaryString.charCodeAt(i);
        }
        
        return bytes.buffer;
    }

    /**
     * Get document information
     */
    async getDocumentInfo() {
        if (!app.activeDocument) {
            return null;
        }

        const doc = app.activeDocument;
        return {
            name: doc.name,
            width: doc.width.value,
            height: doc.height.value,
            resolution: doc.resolution,
            mode: doc.mode,
            layers: doc.layers.length
        };
    }

    /**
     * Check if document meets requirements
     */
    validateDocument() {
        if (!app.activeDocument) {
            return { isValid: false, error: "No document open" };
        }

        const doc = app.activeDocument;
        const issues = [];

        if (doc.width.value < 64 || doc.height.value < 64) {
            issues.push("Document is too small (minimum 64x64 pixels)");
        }

        if (doc.mode !== photoshop.DocumentMode.RGB) {
            issues.push("Document must be in RGB mode");
        }

        return {
            isValid: issues.length === 0,
            issues: issues
        };
    }
}

module.exports = PhotoshopUtils;