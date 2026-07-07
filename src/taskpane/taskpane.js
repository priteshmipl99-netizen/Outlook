/*
 * Employee Issue Checklist — Outlook task pane logic.
 *
 * Loads a checklist template based on the selected issue type, lets the
 * agent tick / edit / add steps, then inserts a formatted checklist into
 * the current email using the Office.js mailbox API.
 */

/* Checklist templates keyed by issue category. */
const TEMPLATES = {
  it: [
    "Confirm the affected device, OS and application version",
    "Reproduce the issue and capture a screenshot or error message",
    "Check for pending OS / software updates",
    "Restart the device and the affected application",
    "Verify network / VPN connectivity",
    "Search the knowledge base for a known fix",
    "Escalate to the relevant IT team if unresolved",
    "Record the resolution and notify the employee",
  ],
  hr: [
    "Acknowledge the request and confirm confidentiality",
    "Verify the employee's identity and department",
    "Gather the relevant details and supporting documents",
    "Check applicable company policy",
    "Consult the HR partner or manager if required",
    "Agree on next steps and a target date with the employee",
    "Document the case in the HR system",
    "Follow up to confirm the matter is resolved",
  ],
  access: [
    "Confirm the employee's identity and manager",
    "Identify the system or resource requiring access",
    "Verify the request is approved by the resource owner",
    "Check the employee's current role and permissions",
    "Grant or reset the access as approved",
    "Test that the access works as expected",
    "Log the change in the access-management system",
    "Notify the employee that access is ready",
  ],
  onboarding: [
    "Create the employee's user account and email",
    "Assign hardware (laptop, phone, peripherals)",
    "Grant access to core systems and tools",
    "Add to relevant distribution lists and teams",
    "Share the onboarding schedule and welcome pack",
    "Schedule the day-one orientation session",
    "Confirm payroll and benefits setup",
    "Check in at the end of week one",
  ],
  offboarding: [
    "Confirm the last working day with HR / manager",
    "Disable system and email access on the exit date",
    "Collect company hardware and assets",
    "Revoke building / badge access",
    "Transfer files, ownership and responsibilities",
    "Remove from distribution lists and teams",
    "Complete the exit interview",
    "Finalise payroll and archive the records",
  ],
  general: [
    "Log the issue with date, time and reporter",
    "Clarify the problem and expected outcome",
    "Assess the priority and impact",
    "Identify the owner responsible for resolution",
    "Agree on the next action and a due date",
    "Work the issue and keep the employee updated",
    "Confirm the resolution with the employee",
    "Close the issue and record the outcome",
  ],
};

const CATEGORY_LABELS = {
  it: "IT / Hardware & Software",
  hr: "HR / People",
  access: "Account & Access",
  onboarding: "Onboarding",
  offboarding: "Offboarding",
  general: "General Issue",
};

/* Current in-memory checklist: [{ text, done }] */
let items = [];
let priority = "Medium";

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    return;
  }
  wireUpUi();
  loadTemplate(document.getElementById("category").value);
});

function wireUpUi() {
  document.getElementById("category").addEventListener("change", (e) => {
    loadTemplate(e.target.value);
  });

  document.getElementById("add-btn").addEventListener("click", addCustomItem);
  document.getElementById("new-item").addEventListener("keydown", (e) => {
    if (e.key === "Enter") addCustomItem();
  });

  document.querySelectorAll(".pri").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".pri").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      priority = btn.dataset.priority;
    });
  });

  document.getElementById("insert-btn").addEventListener("click", insertChecklist);
  document.getElementById("reset-btn").addEventListener("click", () => {
    loadTemplate(document.getElementById("category").value);
    setStatus("Checklist reset.", "");
  });
}

function loadTemplate(category) {
  const template = TEMPLATES[category] || TEMPLATES.general;
  items = template.map((text) => ({ text, done: false }));
  renderChecklist();
}

function addCustomItem() {
  const input = document.getElementById("new-item");
  const text = input.value.trim();
  if (!text) return;
  items.push({ text, done: false });
  input.value = "";
  input.focus();
  renderChecklist();
}

function renderChecklist() {
  const list = document.getElementById("checklist");
  list.innerHTML = "";

  items.forEach((item, index) => {
    const li = document.createElement("li");
    if (item.done) li.classList.add("done");

    const cb = document.createElement("input");
    cb.type = "checkbox";
    cb.checked = item.done;
    cb.setAttribute("aria-label", item.text);
    cb.addEventListener("change", () => {
      items[index].done = cb.checked;
      renderChecklist();
    });

    const span = document.createElement("span");
    span.className = "item-text";
    span.textContent = item.text;
    span.addEventListener("click", () => {
      items[index].done = !items[index].done;
      renderChecklist();
    });

    const remove = document.createElement("button");
    remove.className = "remove-item";
    remove.type = "button";
    remove.textContent = "×";
    remove.setAttribute("aria-label", "Remove step");
    remove.addEventListener("click", () => {
      items.splice(index, 1);
      renderChecklist();
    });

    li.append(cb, span, remove);
    list.appendChild(li);
  });

  updateProgress();
}

function updateProgress() {
  const done = items.filter((i) => i.done).length;
  document.getElementById("progress").textContent = `${done} / ${items.length} done`;
}

/* Build an HTML checklist and insert it into the email body. */
function insertChecklist() {
  if (items.length === 0) {
    setStatus("Add at least one step before inserting.", "error");
    return;
  }

  const category = CATEGORY_LABELS[document.getElementById("category").value];
  const employee = document.getElementById("employee").value.trim();
  const html = buildChecklistHtml(category, employee);

  const item = Office.context.mailbox.item;

  // In compose mode the body is editable; in read mode we fall back to a reply.
  if (item.body && typeof item.body.setSelectedDataAsync === "function" && isComposeMode(item)) {
    item.body.setSelectedDataAsync(
      html,
      { coercionType: Office.CoercionType.Html },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          setStatus("Checklist inserted into the email.", "success");
        } else {
          setStatus("Could not insert: " + result.error.message, "error");
        }
      }
    );
  } else {
    // Read surface — open a reply pre-filled with the checklist.
    item.displayReplyForm({ htmlBody: html });
    setStatus("Reply opened with the checklist.", "success");
  }
}

function isComposeMode(item) {
  // Compose items expose setAsync on the subject; read items do not.
  return item.subject && typeof item.subject.setAsync === "function";
}

function buildChecklistHtml(category, employee) {
  const rows = items
    .map((i) => {
      const box = i.done ? "&#9745;" : "&#9744;"; // ballot box with / without check
      const style = i.done
        ? 'style="color:#605e5c;text-decoration:line-through;"'
        : "";
      return `<li ${style}><span style="font-size:15px;">${box}</span> ${escapeHtml(i.text)}</li>`;
    })
    .join("");

  const doneCount = items.filter((i) => i.done).length;
  const priorityColor =
    priority === "Urgent" ? "#d13438" :
    priority === "High" ? "#c19c00" :
    priority === "Low" ? "#605e5c" : "#0f6cbd";

  return `
<div style="font-family:'Segoe UI',Arial,sans-serif;font-size:14px;color:#242424;border:1px solid #e1dfdd;border-radius:6px;padding:14px 16px;max-width:560px;">
  <div style="font-size:16px;font-weight:600;color:#0a4f8a;margin-bottom:4px;">Employee Issue Checklist</div>
  <div style="font-size:12.5px;color:#605e5c;margin-bottom:10px;">
    ${escapeHtml(category)}${employee ? " &middot; " + escapeHtml(employee) : ""}
    &middot; <span style="color:${priorityColor};font-weight:600;">${priority} priority</span>
  </div>
  <ul style="list-style:none;padding:0;margin:0;line-height:1.9;">
    ${rows}
  </ul>
  <div style="font-size:12px;color:#605e5c;margin-top:10px;border-top:1px solid #e1dfdd;padding-top:8px;">
    Progress: ${doneCount} of ${items.length} steps complete
  </div>
</div>`;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function setStatus(message, type) {
  const el = document.getElementById("status");
  el.textContent = message;
  el.className = "status" + (type ? " " + type : "");
}
