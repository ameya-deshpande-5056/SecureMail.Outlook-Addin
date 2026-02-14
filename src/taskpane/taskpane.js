/*

The file 'keycred.js' has been ignored for obvious reasons, 
so create it inside /src/ and use the following format for it:

export const REPORT_URL = "https://your.power.automate.endpoint.url";

*/
import { REPORT_URL } from "../keycred";

Office.onReady(() => {
  document.getElementById("scanButton").onclick = scanEmailFromTaskPane;
  document.getElementById("reportButton").onclick = reportEmailFromTaskPane;
});

async function scanEmailFromTaskPane() {
  const resultDiv = document.getElementById("result");
  resultDiv.style.display = "block";
  resultDiv.className = "loading";
  resultDiv.innerHTML = "Scanning email with AI...";

  try {
    const item = Office.context.mailbox.item;

    const subject = item.subject || "";
    const from = item.from?.emailAddress || "";
    const fromName = item.from?.displayName || "";
    const to = item.to?.map(r => ({ name: r.displayName, email: r.emailAddress }).email) || [];
    const body = await new Promise(r => item.body.getAsync("text", res => r(res.value)));
    const attachments = item.attachments?.map(a => `${a.name} (${a.size} bytes)`).join("; ") || "None";

    const emailText = `
    {
      "from": "${from}",
      "to": "${to}",
      "subject": "${subject}",
      "bodyPreview": "${body.substring(0, 4000)}",
      "receivedAt" : "${item.dateTimeCreated?.toISOString() || ""}"
    }`;

    const response = await fetch("https://localhost:7161/api/EmailScan/scan", {
      method: "POST",
      mode: "cors",
      headers: { "Content-Type": "application/json" },
      body: emailText
    });

    const data = await response.json();

    const metaText = `
    {
      "Subject": "${item.subject}",
      "Sender": "${item.sender.emailAddress}",
      "BodyPreview": "${body.substring(0, 2000)}",
      "ReceivedAt": "${item.dateTimeCreated?.toISOString()}",
      "RiskScore": ${data.riskScore}
    }`;

    const _ = await fetch(REPORT_URL, {
      method: "POST",
      mode: "cors",
      headers: { "Content-Type": "application/json" },
      body: metaText
    });

    console.log(_);
    if (_.status == 200) {
      showToast("Email reported successfully.", "success");
    } else {
      showToast(`Error: ${_.status} - ${_.statusText}`, "error")
    }

    const isThreat = data.category === "High-Risk";
    const isSuspicious = data.category === "Suspicious";
    resultDiv.className = isThreat ? "threat" : isSuspicious ? "suspicious" : "safe";
    resultDiv.innerHTML = `
      <strong>${isThreat ? "THREAT DETECTED" : isSuspicious ? "SUSPICIOUS MAIL" : "SAFE EMAIL"}</strong><br/>
      Verdict: <strong>${data.category}</strong> (${isThreat || isSuspicious ? data.riskScore : 100 - data.riskScore}% confidence)
      <br/><br/>
      <small>${data.explanation || ""}</small>
    `;
  } catch (err) {
    console.error(err);
    resultDiv.className = "threat";
    resultDiv.innerHTML = `Scan failed: ${err.message}`;
  }
}

async function reportEmailFromTaskPane() {
  const resultDiv = document.getElementById("result");
  resultDiv.style.display = "block";
  resultDiv.className = "loading";
  resultDiv.innerHTML = `
    Collecting full email metadata for reporting...
  `;

  try {
    const item = Office.context.mailbox.item;

    // Get full body (HTML + Text)
    const bodyHtml = await new Promise(r => item.body.getAsync("html", res => r(res.value || "")));
    const bodyText = await new Promise(r => item.body.getAsync("text", res => r(res.value || "")));

    // Get full internet headers
    const headers = await new Promise(r => item.getAllInternetHeadersAsync(res => r(res.value || "")));

    // Get all attachment details
    const attachments = item.attachments.map(att => ({
      name: att.name,
      size: att.size,
      id: att.id,
      isInline: att.isInline
    }));

    // Build comprehensive metadata object
    const metadata = {
      exportedAt: new Date().toISOString(),
      messageId: item.itemId,
      conversationId: item.conversationId,
      subject: item.subject || "",
      from: {
        name: item.from?.displayName || "",
        email: item.from?.emailAddress || ""
      },
      sender: item.sender ? {
        name: item.sender.displayName,
        email: item.sender.emailAddress
      } : null,
      toRecipients: item.to?.map(r => ({ name: r.displayName, email: r.emailAddress })) || [],
      ccRecipients: item.cc?.map(r => ({ name: r.displayName, email: r.emailAddress })) || [],
      bccRecipients: item.bcc?.map(r => ({ name: r.displayName, email: r.emailAddress })) || [],
      dateTimeCreated: item.dateTimeCreated?.toISOString() || null,
      dateTimeModified: item.dateTimeModified?.toISOString() || null,
      receivedDateTime: item.normalizedBody ? item.dateTimeCreated : null, // fallback
      internetMessageHeaders: headers,
      bodyPreview: item.bodyPreview || "",
      body: {
        html: bodyHtml,
        text: bodyText
      },
      attachments: attachments,
      hasAttachments: item.attachments.length > 0,
      importance: item.importance,
      isRead: item.isRead
    };

    const metaText = `
    {      
      "Subject": "${item.subject}",
      "Sender": "${item.sender.emailAddress}",
      "BodyPreview": "${bodyText}",
      "ReceivedAt": "${item.dateTimeCreated?.toISOString()}"
    }`;

    const response = await fetch(REPORT_URL, {
      method: "POST",
      mode: "cors",
      headers: { "Content-Type": "application/json" },
      body: metaText
    });

    console.log(response);
    if (response.status == 200) {
      showToast("Email reported successfully.", "success");
    } else {
      showToast(`Error: ${_.status} - ${_.statusText}`, "error")
    }

    // Create downloadable JSON blob
    const blob = new Blob([JSON.stringify(metadata, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);

    const safeSubject = (item.subject || "email").replace(/[^a-z0-9]/gi, '_').toLowerCase();
    const filename = `email_metadata_${safeSubject}_${new Date().toISOString().split('T')[0]}.json`;

    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();

    // Cleanup
    setTimeout(() => {
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 100);

    // Update UI
    resultDiv.className = "safe";
    resultDiv.innerHTML = `
      <strong>Complete metadata eollected!</strong><br/>
      <div style="word-break: break-all; padding:8px 12px; font-size:0.9em; max-height:80px; overflow-y:auto;">
      File: <code>${filename}</code></div><br/><br/>
      Email reported to SOC successfully.
    `;

  } catch (err) {
    resultDiv.className = "threat";
    resultDiv.innerHTML = `Failed to export metadata: ${err.message}`;
    console.error("Metadata export error:", err);
  }
}

function showToast(message, type = "info", duration = 3000) {
  const container = document.getElementById("toast-container");

  const toast = document.createElement("div");
  toast.className = `toast toast-${type}`;
  toast.textContent = message;

  container.appendChild(toast);

  // Trigger fade-in
  setTimeout(() => toast.classList.add("show"), 10);

  // Remove after duration
  setTimeout(() => {
    toast.classList.remove("show");
    setTimeout(() => toast.remove(), 400);
  }, duration);
}

