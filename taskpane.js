Office.onReady((info) => {
    if (info.host === Office.HostType.Word) {
        document.getElementById("run-check").onclick = analyzeContract;
    }
});

async function analyzeContract() {
    const status = document.getElementById("status");
    const resultDiv = document.getElementById("result");
    
    status.innerText = "Reading company policy and document...";
    resultDiv.innerText = "Analyzing...";

    try {
        // 1. Load Local Company Policy
        const policyReq = await fetch("company_policy.txt");
        const policy = await policyReq.text();

        // 2. Get Highlighted Text from Word
        await Word.run(async (context) => {
            const selection = context.document.getSelection();
            selection.load("text");
            await context.sync();
            const vendorText = selection.text;

            if (!vendorText || vendorText.length < 5) {
                resultDiv.innerText = "Error: Please highlight some text in the document first.";
                return;
            }

            // 3. Call Local AI (Ollama)
            const response = await fetch("http://127.0.0.1:11434/api/generate", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({
                    model: "llama3.1", 
                    system: `You are a legal expert for a Renewable Energy company. 
                             Strictly follow these company rules: ${policy}`,
                    prompt: `A vendor changed a term to: "${vendorText}". 
                             1. Explain what this means in simple terms.
                             2. Tell me if it violates our policy.
                             3. Suggest a specific counter-offer text to revert back.`,
                    stream: false
                })
            });

            const data = await response.json();
            resultDiv.innerText = data.response;
            status.innerText = "Analysis Complete.";
        });
    } catch (err) {
        status.innerText = "Offline Error.";
        resultDiv.innerText = "Make sure the AI Engine (Start-Assistant.bat) is running.";
    }
}

// Ensure this line in your taskpane.js looks like this:
const policyReq = await fetch("company_policy.txt"); 
// This tells the browser: "Look for this file in the same GitHub folder as this script."