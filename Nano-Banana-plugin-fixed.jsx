// Nano-Banana-Flux-Kontext.jsx - Production Version with kie.ai API
// A Photoshop plugin for AI-powered image generation
// Supports: Nano Banana (Replicate) and Flux Kontext (kie.ai)
#target photoshop

// ============================================================================
// CONFIGURATION
// ============================================================================
var CONFIG = {
    DEBUG_MODE: true,  // Set to true to see detailed logs
    PLUGIN_NAME: "Nano Banana & Flux Kontext",
    PREFS_FILE_NAME: "NanoBanana_Preferences.txt",
    REPLICATE_API_URL: "https://api.replicate.com/v1",
    KIE_API_URL: "https://api.kie.ai/api/v1",
    NANO_BANANA_MODEL: "fofr/flux-nano-banana",
    TIMEOUT_MS: 300000, // 5 minutes
    POLL_INTERVAL_MS: 3000 // 3 seconds
};

// ============================================================================
// POLYFILLS AND COMPATIBILITY
// ============================================================================

// JSON polyfill for ExtendScript
if (typeof JSON === "undefined") {
    JSON = {};
}

if (typeof JSON.stringify !== "function") {
    JSON.stringify = function(obj) {
        var t = typeof obj;
        if (t !== "object" || obj === null) {
            if (t === "string") {
                return '"' + obj.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\n/g, '\\n').replace(/\r/g, '\\r').replace(/\t/g, '\\t') + '"';
            }
            return String(obj);
        } else {
            var n, v, json = [], arr = (obj && obj.constructor === Array);
            for (n in obj) {
                if (obj.hasOwnProperty(n)) {
                    v = obj[n];
                    t = typeof v;
                    if (t === "string") {
                        v = '"' + v.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\n/g, '\\n').replace(/\r/g, '\\r').replace(/\t/g, '\\t') + '"';
                    } else if (t === "object" && v !== null) {
                        v = JSON.stringify(v);
                    }
                    json.push((arr ? "" : '"' + n + '":') + String(v));
                }
            }
            return (arr ? "[" : "{") + String(json) + (arr ? "]" : "}");
        }
    };
}

if (typeof JSON.parse !== "function") {
    JSON.parse = function(str) {
        try {
            return eval("(" + str + ")");
        } catch (e) {
            throw new Error("JSON parse error: " + e.message);
        }
    };
}

// Date.toISOString polyfill
if (typeof Date.prototype.toISOString !== 'function') {
    Date.prototype.toISOString = function() {
        function pad(number) {
            return number < 10 ? '0' + number : number;
        }
        return this.getFullYear() + '-' + pad(this.getMonth() + 1) + '-' + pad(this.getDate()) +
               'T' + pad(this.getHours()) + ':' + pad(this.getMinutes()) + ':' + pad(this.getSeconds()) + 'Z';
    };
}

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

function log(message) {
    if (CONFIG.DEBUG_MODE) {
        $.writeln("[NanoBanana] " + message);
    }
}

function getPreferencesFile() {
    var tempFolder = Folder.temp;
    return new File(tempFolder.fsName + "/" + CONFIG.PREFS_FILE_NAME);
}

function saveAPIKeys(replicateKey, kieKey) {
    try {
        var prefsFile = getPreferencesFile();
        var content = "replicateApiKey=" + (replicateKey || "") + "\n";
        content += "kieApiKey=" + (kieKey || "") + "\n";
        content += "savedOn=" + new Date().toISOString() + "\n";
        
        var parentDir = prefsFile.parent;
        if (!parentDir.exists) {
            parentDir.create();
        }
        
        prefsFile.open("w");
        prefsFile.write(content);
        prefsFile.close();
        
        log("API keys saved successfully");
        return true;
    } catch (e) {
        alert("Error saving API keys: " + e.message);
        return false;
    }
}

function loadAPIKeys() {
    try {
        var prefsFile = getPreferencesFile();
        if (prefsFile.exists) {
            prefsFile.open("r");
            var content = prefsFile.read();
            prefsFile.close();
            
            var keys = {replicate: null, kie: null};
            var lines = content.split('\n');
            
            for (var i = 0; i < lines.length; i++) {
                var line = lines[i].replace(/^\s+|\s+$/g, '');
                if (line.indexOf('replicateApiKey=') === 0) {
                    keys.replicate = line.substring(16);
                } else if (line.indexOf('kieApiKey=') === 0) {
                    keys.kie = line.substring(10);
                }
            }
            return keys;
        }
    } catch (e) {
        log("Error loading API keys: " + e.message);
    }
    return {replicate: null, kie: null};
}

function getSelectionBounds() {
    if (!app.documents.length) return null;
    
    var doc = app.activeDocument;
    var originalRulerUnits = app.preferences.rulerUnits;
    app.preferences.rulerUnits = Units.PIXELS;
    
    try {
        var selBounds = doc.selection.bounds;
        
        // Use the .as() method to properly convert UnitValue to numbers
        var bounds = {
            left: Math.round(selBounds[0].as('px')),
            top: Math.round(selBounds[1].as('px')),
            right: Math.round(selBounds[2].as('px')),
            bottom: Math.round(selBounds[3].as('px'))
        };
        
        bounds.width = bounds.right - bounds.left;
        bounds.height = bounds.bottom - bounds.top;
        
        app.preferences.rulerUnits = originalRulerUnits;
        return bounds;
    } catch (e) {
        app.preferences.rulerUnits = originalRulerUnits;
        return null;
    }
}

function exportSelectionToBase64() {
    var doc = app.activeDocument;
    var originalRulerUnits = app.preferences.rulerUnits;
    
    try {
        // Force ruler units to pixels
        app.preferences.rulerUnits = Units.PIXELS;
        
        var tempFolder = Folder.temp;
        var tempFile = new File(tempFolder.fsName + "/nanobana_temp_" + new Date().getTime() + ".png");
        
        // Copy selection
        doc.selection.copy();
        
        // Create new document using ActionDescriptor (more reliable for PS 2024)
        var desc1 = new ActionDescriptor();
        var desc2 = new ActionDescriptor();
        
        desc2.putString(stringIDToTypeID("preset"), "Default Photoshop Size");
        desc2.putInteger(stringIDToTypeID("width"), 4000);
        desc2.putInteger(stringIDToTypeID("height"), 4000);
        desc2.putDouble(stringIDToTypeID("resolution"), 72);
        desc2.putString(stringIDToTypeID("fill"), "white");
        desc2.putInteger(stringIDToTypeID("depth"), 8);
        desc2.putString(stringIDToTypeID("mode"), "RGBColorMode");
        
        desc1.putObject(stringIDToTypeID("new"), stringIDToTypeID("document"), desc2);
        executeAction(stringIDToTypeID("make"), desc1, DialogModes.NO);
        
        var tempDoc = app.activeDocument;
        
        // Paste and trim
        tempDoc.paste();
        tempDoc.trim(TrimType.TRANSPARENT);
        
        // Save as PNG
        var pngOptions = new PNGSaveOptions();
        pngOptions.compression = 6;
        tempDoc.saveAs(tempFile, pngOptions, true);
        tempDoc.close(SaveOptions.DONOTSAVECHANGES);
        
        // Read file as binary
        tempFile.encoding = "BINARY";
        tempFile.open("r");
        var imageData = tempFile.read();
        tempFile.close();
        
        // Convert to base64
        var base64 = base64Encode(imageData);
        tempFile.remove();
        
        app.preferences.rulerUnits = originalRulerUnits;
        return "data:image/png;base64," + base64;
        
    } catch (e) {
        app.preferences.rulerUnits = originalRulerUnits;
        throw new Error("Failed to export selection: " + e.message);
    }
}

function base64Encode(data) {
    var base64chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    var result = "";
    var i = 0;
    
    while (i < data.length) {
        var byte1 = data.charCodeAt(i++) & 0xff;
        if (i === data.length) {
            result += base64chars.charAt(byte1 >> 2);
            result += base64chars.charAt((byte1 & 0x3) << 4);
            result += "==";
            break;
        }
        
        var byte2 = data.charCodeAt(i++) & 0xff;
        if (i === data.length) {
            result += base64chars.charAt(byte1 >> 2);
            result += base64chars.charAt(((byte1 & 0x3) << 4) | (byte2 >> 4));
            result += base64chars.charAt((byte2 & 0xf) << 2);
            result += "=";
            break;
        }
        
        var byte3 = data.charCodeAt(i++) & 0xff;
        result += base64chars.charAt(byte1 >> 2);
        result += base64chars.charAt(((byte1 & 0x3) << 4) | (byte2 >> 4));
        result += base64chars.charAt(((byte2 & 0xf) << 2) | (byte3 >> 6));
        result += base64chars.charAt(byte3 & 0x3f);
    }
    
    return result;
}

function getForegroundColorHex() {
    var color = app.foregroundColor;
    var r = Math.round(color.rgb.red).toString(16);
    var g = Math.round(color.rgb.green).toString(16);
    var b = Math.round(color.rgb.blue).toString(16);
    
    if (r.length === 1) r = "0" + r;
    if (g.length === 1) g = "0" + g;
    if (b.length === 1) b = "0" + b;
    
    return "#" + r + g + b;
}

// ============================================================================
// API FUNCTIONS - REPLICATE (for Nano Banana)
// ============================================================================

function makeReplicateCall(apiKey, endpoint, method, data) {
    var isWindows = $.os.indexOf("Windows") !== -1;
    if (isWindows) {
        return makeAPICallWindows(CONFIG.REPLICATE_API_URL + endpoint, apiKey, method, data, "Token");
    } else {
        return makeAPICallMac(CONFIG.REPLICATE_API_URL + endpoint, apiKey, method, data, "Token");
    }
}

function createReplicatePrediction(apiKey, inputs) {
    var data = {
        version: CONFIG.NANO_BANANA_MODEL,
        input: inputs
    };
    
    return makeReplicateCall(apiKey, "/predictions", "POST", data);
}

function getReplicatePrediction(apiKey, predictionId) {
    return makeReplicateCall(apiKey, "/predictions/" + predictionId, "GET", null);
}

// ============================================================================
// API FUNCTIONS - KIE.AI (for Flux Kontext)
// ============================================================================

function makeKieCall(apiKey, endpoint, method, data) {
    var isWindows = $.os.indexOf("Windows") !== -1;
    if (isWindows) {
        return makeAPICallWindows(CONFIG.KIE_API_URL + endpoint, apiKey, method, data, "Bearer");
    } else {
        return makeAPICallMac(CONFIG.KIE_API_URL + endpoint, apiKey, method, data, "Bearer");
    }
}

function createKieGeneration(apiKey, options) {
    var data = {
        prompt: options.prompt,
        model: options.model || "flux-kontext-pro",
        aspectRatio: "1:1"
    };
    
    if (options.inputImage) {
        data.inputImage = options.inputImage;
    }
    
    if (options.enableTranslation !== undefined) {
        data.enableTranslation = options.enableTranslation;
    }
    
    if (options.promptUpsampling !== undefined) {
        data.promptUpsampling = options.promptUpsampling;
    }
    
    return makeKieCall(apiKey, "/flux/kontext/generate", "POST", data);
}

function getKieTask(apiKey, taskId) {
    return makeKieCall(apiKey, "/flux/kontext/result?taskId=" + taskId, "GET", null);
}

// ============================================================================
// GENERIC API CALL FUNCTIONS
// ============================================================================

function makeAPICallMac(url, apiKey, method, data, authType) {
    try {
        var tempFolder = Folder.temp;
        var requestFile = new File(tempFolder.fsName + "/nanobana_request_" + new Date().getTime() + ".json");
        var responseFile = new File(tempFolder.fsName + "/nanobana_response_" + new Date().getTime() + ".json");
        
        if (data) {
            requestFile.open("w");
            requestFile.write(JSON.stringify(data));
            requestFile.close();
        }
        
        var cmd = 'curl -s -X ' + method + ' "' + url + '" ';
        cmd += '-H "Authorization: ' + authType + ' ' + apiKey + '" ';
        cmd += '-H "Content-Type: application/json" ';
        
        if (data && method === "POST") {
            cmd += '-d @"' + requestFile.fsName + '" ';
        }
        
        cmd += '> "' + responseFile.fsName + '"';
        
        log("Executing: " + cmd);
        app.system(cmd);
        
        var waitCount = 0;
        while (!responseFile.exists && waitCount < 50) {
            $.sleep(100);
            waitCount++;
        }
        
        if (!responseFile.exists) {
            throw new Error("API call timeout - no response received");
        }
        
        responseFile.open("r");
        var responseText = responseFile.read();
        responseFile.close();
        
        if (requestFile.exists) requestFile.remove();
        if (responseFile.exists) responseFile.remove();
        
        log("API Response: " + responseText);
        
        if (!responseText || responseText === "") {
            throw new Error("Empty response from API");
        }
        
        return JSON.parse(responseText);
        
    } catch (e) {
        throw new Error("API call failed: " + e.message);
    }
}

function makeAPICallWindows(url, apiKey, method, data, authType) {
    try {
        var tempFolder = Folder.temp;
        var scriptFile = new File(tempFolder.fsName + "\\nanobana_curl_" + new Date().getTime() + ".bat");
        var requestFile = new File(tempFolder.fsName + "\\nanobana_request_" + new Date().getTime() + ".json");
        var responseFile = new File(tempFolder.fsName + "\\nanobana_response_" + new Date().getTime() + ".txt");
        
        if (data) {
            requestFile.open("w");
            requestFile.write(JSON.stringify(data));
            requestFile.close();
        }
        
        var batContent = '@echo off\n';
        batContent += 'curl -s -X ' + method + ' "' + url + '" ';
        batContent += '-H "Authorization: ' + authType + ' ' + apiKey + '" ';
        batContent += '-H "Content-Type: application/json" ';
        
        if (data && method === "POST") {
            batContent += '-d @"' + requestFile.fsName + '" ';
        }
        
        batContent += '> "' + responseFile.fsName + '"\n';
        
        scriptFile.open("w");
        scriptFile.write(batContent);
        scriptFile.close();
        
        log("Executing Windows batch script");
        app.system("cmd /c \"" + scriptFile.fsName + "\"");
        
        var waitCount = 0;
        while (!responseFile.exists && waitCount < 50) {
            $.sleep(100);
            waitCount++;
        }
        
        if (!responseFile.exists) {
            throw new Error("API call timeout");
        }
        
        responseFile.open("r");
        var responseText = responseFile.read();
        responseFile.close();
        
        if (scriptFile.exists) scriptFile.remove();
        if (requestFile.exists) requestFile.remove();
        if (responseFile.exists) responseFile.remove();
        
        log("API Response: " + responseText);
        
        if (!responseText || responseText === "") {
            throw new Error("Empty response from API");
        }
        
        return JSON.parse(responseText);
        
    } catch (e) {
        throw new Error("API call failed: " + e.message);
    }
}

function downloadImage(url) {
    var isWindows = $.os.indexOf("Windows") !== -1;
    var tempFolder = Folder.temp;
    var tempFile = new File(tempFolder.fsName + (isWindows ? "\\" : "/") + "nanobana_result_" + new Date().getTime() + ".png");
    
    var cmd;
    if (isWindows) {
        var batFile = new File(tempFolder.fsName + "\\nanobana_download.bat");
        batFile.open("w");
        batFile.write('@echo off\ncurl -s -o "' + tempFile.fsName + '" "' + url + '"\n');
        batFile.close();
        app.system("cmd /c \"" + batFile.fsName + "\"");
        batFile.remove();
    } else {
        cmd = 'curl -s -o "' + tempFile.fsName + '" "' + url + '"';
        app.system(cmd);
    }
    
    var waitCount = 0;
    while (!tempFile.exists && waitCount < 100) {
        $.sleep(100);
        waitCount++;
    }
    
    if (!tempFile.exists) {
        throw new Error("Failed to download image");
    }
    
    return tempFile;
}

// ============================================================================
// DIALOG FUNCTIONS
// ============================================================================

function showSettingsDialog(currentKeys) {
    var dialog = new Window("dialog", "Settings");
    dialog.orientation = "column";
    dialog.alignChildren = ["fill", "top"];
    dialog.spacing = 10;
    dialog.margins = 16;
    
    // Replicate API Setup
    var replicatePanel = dialog.add("panel", undefined, "Replicate API (for Nano Banana)");
    replicatePanel.alignChildren = ["left", "top"];
    replicatePanel.margins = 10;
    
    var replicateInstructions = replicatePanel.add("statictext", undefined, 
        "1. Sign in at replicate.com with GitHub\n" +
        "2. Go to Account Settings → API tokens\n" +
        "3. Create token and paste below", 
        {multiline: true}
    );
    replicateInstructions.preferredSize.width = 350;
    
    replicatePanel.add("statictext", undefined, "Replicate API Token:");
    var replicateInput = replicatePanel.add("edittext", undefined, currentKeys.replicate || "");
    replicateInput.preferredSize.width = 350;
    replicateInput.preferredSize.height = 25;
    
    // Kie.ai API Setup
    var kiePanel = dialog.add("panel", undefined, "kie.ai API (for Flux Kontext)");
    kiePanel.alignChildren = ["left", "top"];
    kiePanel.margins = 10;
    
    var kieInstructions = kiePanel.add("statictext", undefined, 
        "1. Get API key from kie.ai\n" +
        "2. Paste it below", 
        {multiline: true}
    );
    kieInstructions.preferredSize.width = 350;
    
    kiePanel.add("statictext", undefined, "kie.ai API Key:");
    var kieInput = kiePanel.add("edittext", undefined, currentKeys.kie || "");
    kieInput.preferredSize.width = 350;
    kieInput.preferredSize.height = 25;
    
    // Buttons
    var buttonGroup = dialog.add("group");
    buttonGroup.alignment = "right";
    var okButton = buttonGroup.add("button", undefined, "Save");
    var cancelButton = buttonGroup.add("button", undefined, "Cancel");
    
    okButton.onClick = function() {
        if (replicateInput.text || kieInput.text) {
            if (saveAPIKeys(replicateInput.text, kieInput.text)) {
                dialog.close(1);
            }
        } else {
            alert("Please enter at least one API key");
        }
    };
    
    cancelButton.onClick = function() {
        dialog.close(0);
    };
    
    return dialog.show() === 1;
}

function showMainDialog(apiKeys) {
    var isMac = $.os.indexOf("Mac") !== -1;
    
    var dialog = new Window("dialog", CONFIG.PLUGIN_NAME);
    dialog.orientation = "column";
    dialog.alignChildren = ["fill", "top"];
    dialog.spacing = 10;
    dialog.margins = 16;
    
    // Model selection
    var modelGroup = dialog.add("group");
    modelGroup.add("statictext", undefined, "Model:");
    var modelDropdown = modelGroup.add("dropdownlist", undefined, [
        "Nano Banana (Gemini 2.5 Flash)",
        "Flux Kontext Pro",
        "Flux Kontext Max"
    ]);
    modelDropdown.selection = 0;
    modelDropdown.preferredSize.width = 200;
    
    // API Status
    var statusText = modelGroup.add("statictext", undefined, getAPIStatus(apiKeys, 0));
    
    var settingsButton = modelGroup.add("button", undefined, "Settings");
    
    // Update status when model changes
    modelDropdown.onChange = function() {
        statusText.text = getAPIStatus(apiKeys, modelDropdown.selection.index);
        updatePanelVisibility();
    };
    
    // Prompt input
    var promptGroup = dialog.add("group");
    promptGroup.orientation = "column";
    promptGroup.alignChildren = ["fill", "top"];
    promptGroup.add("statictext", undefined, "Prompt:");
    var promptInput = promptGroup.add("edittext", undefined, "", {multiline: true});
    promptInput.preferredSize = [400, 80];
    
    // Nano Banana options
    var nanoBananaPanel = dialog.add("panel", undefined, "Nano Banana Options");
    nanoBananaPanel.alignChildren = ["left", "top"];
    nanoBananaPanel.margins = 10;
    
    var useForegroundCheck = nanoBananaPanel.add("checkbox", undefined, "Use Foreground Color");
    var useRefImageCheck = null;
    var refImageFile = null;
    
    if (isMac) {
        useRefImageCheck = nanoBananaPanel.add("checkbox", undefined, "Use Reference Image");
        var refImageButton = nanoBananaPanel.add("button", undefined, "Select Reference Image...");
        refImageButton.enabled = false;
        
        useRefImageCheck.onClick = function() {
            refImageButton.enabled = useRefImageCheck.value;
        };
        
        refImageButton.onClick = function() {
            var file = File.openDialog("Select reference image", "*.png;*.jpg;*.jpeg");
            if (file) {
                refImageFile = file;
                refImageButton.text = "Reference: " + file.name;
            }
        };
    }
    
    // Flux Kontext options
    var fluxPanel = dialog.add("panel", undefined, "Flux Kontext Options");
    fluxPanel.alignChildren = ["left", "top"];
    fluxPanel.margins = 10;
    
    var enableTranslationCheck = fluxPanel.add("checkbox", undefined, "Enable Translation");
    enableTranslationCheck.value = true;
    var promptUpsamplingCheck = fluxPanel.add("checkbox", undefined, "Prompt Upsampling");
    promptUpsamplingCheck.value = true;
    
    // General options
    var optionsGroup = dialog.add("group");
    var upscaleCheck = optionsGroup.add("checkbox", undefined, "Upscale result (2x)");
    var newDocCheck = optionsGroup.add("checkbox", undefined, "Output to new document");
    
    // Update visibility
    function updatePanelVisibility() {
        var isNanoBanana = modelDropdown.selection.index === 0;
        nanoBananaPanel.visible = isNanoBanana;
        fluxPanel.visible = !isNanoBanana;
        dialog.layout.layout(true);
    }
    
    updatePanelVisibility();
    
    // Buttons
    var buttonGroup = dialog.add("group");
    buttonGroup.alignment = "right";
    var generateButton = buttonGroup.add("button", undefined, "Generate");
    var cancelButton = buttonGroup.add("button", undefined, "Cancel");
    
    generateButton.onClick = function() {
        if (!promptInput.text) {
            alert("Please enter a prompt");
            return;
        }
        
        var modelIndex = modelDropdown.selection.index;
        
        // Check API key availability
        if (modelIndex === 0 && !apiKeys.replicate) {
            alert("Replicate API key not configured. Please check settings.");
            return;
        }
        if (modelIndex > 0 && !apiKeys.kie) {
            alert("kie.ai API key not configured. Please check settings.");
            return;
        }
        
        var result = {
            modelIndex: modelIndex,
            prompt: promptInput.text,
            useForegroundColor: useForegroundCheck.value,
            useReferenceImage: isMac && useRefImageCheck && useRefImageCheck.value,
            referenceImageFile: isMac && refImageFile ? refImageFile : null,
            enableTranslation: enableTranslationCheck.value,
            promptUpsampling: promptUpsamplingCheck.value,
            upscale: upscaleCheck.value,
            outputToNewDoc: newDocCheck.value
        };
        
        dialog.close(1);
        processGeneration(apiKeys, result);
    };
    
    cancelButton.onClick = function() {
        dialog.close(0);
    };
    
    settingsButton.onClick = function() {
        if (showSettingsDialog(apiKeys)) {
            alert("API keys updated! Please restart the script.");
            dialog.close(0);
        }
    };
    
    dialog.show();
}

function getAPIStatus(apiKeys, modelIndex) {
    if (modelIndex === 0) {
        return apiKeys.replicate ? "✓ Replicate" : "✗ Replicate";
    } else {
        return apiKeys.kie ? "✓ kie.ai" : "✗ kie.ai";
    }
}

// ============================================================================
// GENERATION LOGIC
// ============================================================================

function processGeneration(apiKeys, options) {
    var progressWin = null;
    
    try {
        var bounds = getSelectionBounds();
        
        if (!bounds) {
            alert("Please make a selection first");
            return;
        }
        
        // Don't use progress window at all for now - just use alerts
        alert("Starting generation...");
        
        var imageBase64 = exportSelectionToBase64();
        
        alert("Selection exported, calling API...");
        
        if (options.modelIndex === 0) {
            processNanoBanana(apiKeys.replicate, options, imageBase64, bounds, progressWin);
        } else {
            processFluxKontext(apiKeys.kie, options, imageBase64, bounds, progressWin);
        }
        
    } catch (e) {
        if (progressWin) progressWin.close();
        alert("Error: " + e.message);
        log("Generation error: " + e.message);
    }
}

function processNanoBanana(apiKey, options, imageBase64, bounds, progressWin) {
    try {
        var inputs = {
            prompt: String(options.prompt),
            image: String(imageBase64)
        };
        
        // Add optional parameters
        if (options.useForegroundColor) {
            inputs.color = String(getForegroundColorHex());
        }
        
        if (options.useReferenceImage && options.referenceImageFile) {
            var refFile = options.referenceImageFile;
            refFile.encoding = "BINARY";
            refFile.open("r");
            var refData = refFile.read();
            refFile.close();
            inputs.reference_image = "data:image/png;base64," + base64Encode(refData);
        }
        
        alert("Calling Replicate API...");
        
        var prediction = createReplicatePrediction(apiKey, inputs);
        
        if (!prediction || !prediction.id) {
            throw new Error("Failed to create prediction: " + JSON.stringify(prediction));
        }
        
        alert("Prediction created: " + prediction.id + "\nWaiting for completion...");
        
        var startTime = new Date().getTime();
        var status = prediction.status || "starting";
        var attempts = 0;
        var maxAttempts = 100;
        
        while (status !== "succeeded" && status !== "failed" && status !== "canceled" && attempts < maxAttempts) {
            if (new Date().getTime() - startTime > CONFIG.TIMEOUT_MS) {
                throw new Error("Generation timeout");
            }
            
            $.sleep(CONFIG.POLL_INTERVAL_MS);
            
            prediction = getReplicatePrediction(apiKey, prediction.id);
            status = prediction.status || "processing";
            attempts++;
            
            alert("Status: " + status + " (attempt " + attempts + ")");
        }
        
        if (status !== "succeeded") {
            throw new Error("Generation failed: " + (prediction.error || status));
        }
        
        alert("Generation succeeded! Downloading...");
        
        var outputUrl = prediction.output;
        if (typeof outputUrl === "object" && outputUrl.length) {
            outputUrl = outputUrl[0];
        }
        
        if (!outputUrl) {
            throw new Error("No output URL in response");
        }
        
        var resultFile = downloadImage(outputUrl);
        
        alert("Downloaded, applying to Photoshop...");
        applyResultToPhotoshop(resultFile, bounds, options);
        
        resultFile.remove();
        
        alert("Generation complete!");
        
    } catch (e) {
        throw e;
    }
}

function processFluxKontext(apiKey, options, imageBase64, bounds, progressWin) {
    try {
        var kieOptions = {
            prompt: String(options.prompt),
            inputImage: String(imageBase64),
            model: options.modelIndex === 1 ? "flux-kontext-pro" : "flux-kontext-max"
        };
        
        // Add optional boolean parameters only if true
        if (options.enableTranslation === true) {
            kieOptions.enableTranslation = true;
        }
        
        if (options.promptUpsampling === true) {
            kieOptions.promptUpsampling = true;
        }
        
        alert("Calling kie.ai Flux Kontext API...");
        
        var response = createKieGeneration(apiKey, kieOptions);
        
        if (!response || response.code !== 200 || !response.data || !response.data.taskId) {
            throw new Error("Failed to create task: " + (response ? response.msg : "No response"));
        }
        
        var taskId = response.data.taskId;
        alert("Task created: " + taskId + "\nWaiting for completion...");
        
        var startTime = new Date().getTime();
        var status = "processing";
        var result = null;
        var attempts = 0;
        var maxAttempts = 100;
        
        while ((status === "processing" || status === "pending") && attempts < maxAttempts) {
            if (new Date().getTime() - startTime > CONFIG.TIMEOUT_MS) {
                throw new Error("Generation timeout");
            }
            
            $.sleep(CONFIG.POLL_INTERVAL_MS);
            
            result = getKieTask(apiKey, taskId);
            
            if (result && result.code === 200 && result.data) {
                status = result.data.status || "processing";
                attempts++;
                alert("Status: " + status + " (attempt " + attempts + ")");
            } else {
                throw new Error("Failed to get task status: " + (result ? result.msg : "No response"));
            }
        }
        
        if (status !== "completed" && status !== "success") {
            throw new Error("Generation failed with status: " + status);
        }
        
        if (!result.data.imageUrl) {
            throw new Error("No image URL in response");
        }
        
        alert("Generation succeeded! Downloading...");
        
        var resultFile = downloadImage(result.data.imageUrl);
        
        alert("Downloaded, applying to Photoshop...");
        applyResultToPhotoshop(resultFile, bounds, options);
        
        resultFile.remove();
        
        alert("Generation complete!");
        
    } catch (e) {
        throw e;
    }
}

function applyResultToPhotoshop(imageFile, bounds, options) {
    var doc = app.activeDocument;
    var originalRulerUnits = app.preferences.rulerUnits;
    app.preferences.rulerUnits = Units.PIXELS;
    
    try {
        if (options.outputToNewDoc) {
            // Get document resolution
            var docRes = doc.resolution;
            
            // Create new document with new UnitValue objects
            var newDoc = app.documents.add(
                new UnitValue(bounds.width, 'px'),
                new UnitValue(bounds.height, 'px'),
                docRes,
                "AI Generated",
                NewDocumentMode.RGB,
                DocumentFill.WHITE
            );
            
            // Open and place the image using simple method
            var placedDoc = app.open(imageFile);
            placedDoc.selection.selectAll();
            placedDoc.selection.copy();
            placedDoc.close(SaveOptions.DONOTSAVECHANGES);
            
            newDoc.paste();
            
            // Resize to fit if needed
            var layer = newDoc.activeLayer;
            var layerBounds = layer.bounds;
            
            // Use .as() method to convert to numbers
            var layerWidth = Math.round(layerBounds[2].as('px') - layerBounds[0].as('px'));
            var layerHeight = Math.round(layerBounds[3].as('px') - layerBounds[1].as('px'));
            
            if (layerWidth !== bounds.width || layerHeight !== bounds.height) {
                var scaleX = (bounds.width / layerWidth) * 100;
                var scaleY = (bounds.height / layerHeight) * 100;
                layer.resize(scaleX, scaleY, AnchorPosition.TOPLEFT);
            }
            
        } else {
            // Store selection coordinates
            var selLeft = bounds.left;
            var selTop = bounds.top;
            var selWidth = bounds.width;
            var selHeight = bounds.height;
            
            // Deselect
            doc.selection.deselect();
            
            // Open the generated image
            var placedDoc = app.open(imageFile);
            placedDoc.selection.selectAll();
            placedDoc.selection.copy();
            placedDoc.close(SaveOptions.DONOTSAVECHANGES);
            
            // Paste into current document
            var layer = doc.paste();
            layer.name = "AI Generated Content";
            
            // Get pasted layer dimensions using .as() method
            var layerBounds = layer.bounds;
            var layerWidth = Math.round(layerBounds[2].as('px') - layerBounds[0].as('px'));
            var layerHeight = Math.round(layerBounds[3].as('px') - layerBounds[1].as('px'));
            
            // Resize to match selection size if needed
            if (Math.abs(layerWidth - selWidth) > 2 || Math.abs(layerHeight - selHeight) > 2) {
                var scaleX = (selWidth / layerWidth) * 100;
                var scaleY = (selHeight / layerHeight) * 100;
                layer.resize(scaleX, scaleY, AnchorPosition.TOPLEFT);
            }
            
            // Position at selection location using .as() method
            var currentBounds = layer.bounds;
            var currentLeft = currentBounds[0].as('px');
            var currentTop = currentBounds[1].as('px');
            
            var offsetX = selLeft - currentLeft;
            var offsetY = selTop - currentTop;
            
            if (Math.abs(offsetX) > 0.5 || Math.abs(offsetY) > 0.5) {
                layer.translate(new UnitValue(offsetX, 'px'), new UnitValue(offsetY, 'px'));
            }
        }
        
        // Apply upscaling if requested
        if (options.upscale) {
            try {
                var targetDoc = options.outputToNewDoc ? app.documents[0] : doc;
                var layer = targetDoc.activeLayer;
                layer.resize(200, 200, AnchorPosition.TOPLEFT);
                log("Result upscaled to 2x resolution");
            } catch (e) {
                log("Upscale failed: " + e.message);
            }
        }
        
    } catch (e) {
        throw new Error("Failed to apply result: " + e.message);
    } finally {
        app.preferences.rulerUnits = originalRulerUnits;
    }
}

function createProgressWindow() {
    try {
        var win = new Window("palette", "Processing");
        win.orientation = "column";
        win.alignChildren = ["fill", "top"];
        win.spacing = 10;
        win.margins = 16;
        
        win.statusText = win.add("statictext", undefined, "Initializing...");
        win.statusText.preferredSize.width = 300;
        win.statusText.preferredSize.height = 30;
        
        // Don't add progressbar - it seems to cause issues
        
        return win;
    } catch (e) {
        throw new Error("Failed to create progress window: " + e.message);
    }
}

function updateProgress(win, message) {
    try {
        if (!win || !win.statusText) {
            return;
        }
        
        win.statusText.text = message;
        // Don't call win.update() - it seems to cause the error
        // The window will update automatically
        
    } catch (e) {
        // Silently fail - progress updates are not critical
        log("Progress update failed: " + e.message);
    }
}

// ============================================================================
// MAIN FUNCTION
// ============================================================================

function main() {
    try {
        // Check Photoshop version
        if (parseInt(app.version) < 22) {
            alert("This plugin requires Photoshop 2021 or later.");
            return;
        }
        
        // Check if document is open
        if (app.documents.length === 0) {
            alert("Please open a document first.");
            return;
        }
        
        // Load API keys
        var apiKeys = loadAPIKeys();
        
        // If no API keys, show settings
        if (!apiKeys.replicate && !apiKeys.kie) {
            alert("Welcome to " + CONFIG.PLUGIN_NAME + "!\n\nLet's set up your API keys first.\n\n" +
                  "You can use:\n" +
                  "- Replicate API for Nano Banana\n" +
                  "- kie.ai API for Flux Kontext\n\n" +
                  "You need at least one API key to continue.");
            
            if (!showSettingsDialog(apiKeys)) {
                return;
            }
            
            apiKeys = loadAPIKeys();
            if (!apiKeys.replicate && !apiKeys.kie) {
                alert("No API keys configured. Please run the script again when you're ready.");
                return;
            }
        }
        
        // Show main dialog
        showMainDialog(apiKeys);
        
    } catch (e) {
        alert("Script error: " + e.message + (e.line ? "\nLine: " + e.line : ""));
        log("Main error: " + e.message);
    }
}

// Run the plugin
main();