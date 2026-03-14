Office.onReady(function() {
  document.getElementById("action").addEventListener("change", function() {
    document.getElementById("custom-block").style.display =
      this.value === "custom" ? "block" : "none";
  });
});

function getEmailBody(callback) {
  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    function(result) {
      callback(result.status === Office.AsyncResultStatus.Succeeded
        ? result.value : "Impossible de lire l'email.");
    }
  );
}

async function executer() {
  const apiKey = document.getElementById("apiKey").value.trim();
  const action = document.getElementById("action").value;

  if (!apiKey) {
    document.getElementById("result").innerText = "⚠️ Entrez votre clé API OpenAI.";
    return;
  }

  const prompts = {
    resumer: "Résume cet email en 3 points clés en français.",
    repondre: "Rédige une réponse professionnelle en français à cet email.",
    traduire: "Traduis cet email en français.",
    extraire: "Extrais les informations clés : dates, références, noms, actions requises."
  };

  document.getElementById("result").innerText = "⏳ Analyse en cours...";

  getEmailBody(async function(corps) {
    const instruction = action === "custom"
      ? document.getElementById("customPrompt").value
      : prompts[action];

    try {
      const response = await fetch("https://api.openai.com/v1/chat/completions", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": "Bearer " + apiKey
        },
        body: JSON.stringify({
          model: "gpt-4o",
          messages: [
            { role: "system", content: "Tu es un assistant expert en logistique et commerce international. Réponds toujours en français sauf si on te demande autre chose." },
            { role: "user", content: instruction + "\n\nEmail :\n" + corps }
          ],
          max_tokens: 600
        })
      });

      const data = await response.json();
      document.getElementById("result").innerText =
        data.choices?.[0]?.message?.content || "Erreur : " + JSON.stringify(data.error);
    } catch (e) {
      document.getElementById("result").innerText = "Erreur réseau : " + e.message;
    }
  });
}

function copier() {
  const texte = document.getElementById("result").innerText;
  navigator.clipboard.writeText(texte).then(() => alert("✅ Copié !"));
}
