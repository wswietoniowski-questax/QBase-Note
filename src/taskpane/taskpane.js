Office.onReady(() => {
  initTaskpane();
});

function initTaskpane() {
  const senderEl = document.getElementById("sender-info");
  const btn = document.getElementById("lookupBtn");

  if (!senderEl || !btn) {
    setStatus("status", "UI noch nicht bereit");
    return;
  }

  btn.addEventListener("click", lookupSender);

  updateSenderDisplay();
  
  Office.context.mailbox.addHandlerAsync(
    Office.EventType.ItemChanged,
    updateSenderDisplay
  );
}

function updateSenderDisplay() {
  const senderEl = document.getElementById("sender-info");
  if (!senderEl) {
    setStatus("status", "Sender-Anzeige nicht verfügbar");
    return;
  }

  const senderInfo = getSenderInfo();

  if (senderInfo.email) {
    senderEl.innerText = `${senderInfo.displayName} <${senderInfo.email}>`;
  } else {
    senderEl.innerText = "—";
    setStatus("status", "Absender noch nicht verfügbar");
  }
}


async function lookupSender() {
  const senderInfo = getSenderInfo();

  if (!senderInfo.email) {
    setStatus("status", "Kein Absender gefunden");
    return;
  }

  setStatus("status", `Suche: ${senderInfo.email}`);

  try {
    const res = await fetch(
      "https://dev-qbase.questax.com:8001/modules/api/outlook-automation/email-lookup",
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ email: senderInfo.email })
      }
    );

    const data = await res.json();
    handleLookupResponse(data);

  } catch {
    setStatus("status", "Service nicht erreichbar");
  }
}

function handleLookupResponse(data) {
  const consultantsSelect = document.getElementById("consultants-candidates");
  consultantsSelect.innerHTML = "";
  consultantsSelect.style.display = "none";

  if (data && Array.isArray(data.consultants)) {
    const consultants = data.consultants;

    consultantsSelect.innerHTML = "";
    consultantsSelect.style.display = "none";

    consultants.forEach(row => {
      const opt = document.createElement("option");

      const fullName = [row.First_Name, row.Last_Name]
        .filter(Boolean)
        .join(" ");

      // ✅ Value: eindeutige ID oder E-Mail
      opt.value = row.Consultant ?? row.EMail;

      // ✅ Label: Name + Mail
      opt.textContent = fullName
        ? `${fullName} (${row.EMail})`
        : row.EMail;

      consultantsSelect.appendChild(opt);
    });

    consultantsSelect.style.display = "block";
    setStatus("consultants-status", `${consultants.length} Einträge gefunden`);
    return;
  }
  
  if (typeof data === "object" && data.EMail) {
    const opt = document.createElement("option");

    const name = [data.First_Name, data.Last_Name]
      .filter(Boolean)
      .join(" ");

    opt.value = data.Consultant ?? data.EMail;
    opt.textContent = name
      ? `${name} (${data.EMail})`
      : data.EMail;

    select.appendChild(opt);

    select.style.display = "block";
    setStatus("status", "1 Eintrag gefunden");
    return;
  }

  if (data?.status === "not_found") {
    setStatus("status", "Kein Benutzer gefunden");
    return;
  }

  if (data?.error) {
    setStatus("status", `Fehler: ${data.error}`);
    return;
  }

  setStatus("status", "Unbekannte Antwort");
}

function setStatus(elId, text) {
  const el = document.getElementById(elId);
  if (el) {
    el.innerText = text;
  }
}

function getSenderInfo() {
  const item = Office.context.mailbox.item;
  const from = item?.from || item?.sender;

  return {
    email: from?.emailAddress ?? null,
    displayName: from?.displayName ?? null
  };
}
