
import { getAccessToken, initializeAuth } from "./authService.js";

const button = document.getElementById("insertButton");

Office.onReady(async () => {
    //const button = document.getElementById("insertButton");
    button.disabled = false;
  
    button.addEventListener("click", insertWidget);
});


async function api_request_with_retry(totalTimeout = 60000) {

    const startTime = Date.now();
    let lastError;

    while (Date.now() - startTime < totalTimeout) {

        try {
            console.log("Attempting API request...");

            const uuid = await api_request();

            if (!uuid) {
                throw new Error("API returned an empty UUID");
            }

            return uuid;

        } catch (err) {

            lastError = err;
            console.warn("API attempt failed:", err);

            // Check remaining time
            const elapsed = Date.now() - startTime;
            const remaining = totalTimeout - elapsed;

            if (remaining <= 0) break;

            // Wait 3 seconds, or whatever time remains
            await new Promise(resolve =>
                setTimeout(resolve, Math.min(3000, remaining))
            );
        }
    }

    throw new Error(
        `API request timed out after 60 seconds. Last error: ${lastError?.message || "Unknown error"}`
    );
}


async function api_request() {

	const msalInstance = await initializeAuth();
	
	const accessToken = await getAccessToken([
		"api://da8a2bde-42f4-43b2-a27c-a194ac1e1b75/access_as_user",
		"api://da8a2bde-42f4-43b2-a27c-a194ac1e1b75/Feedback.Create"
	], msalInstance);

	const param_nombre = document.getElementById("param_nombre").value.trim();
	const param_cc = document.getElementById("param_cc").value.trim();
	const param_ej = document.getElementById("param_ej").value.trim();
    const response = await fetch("https://api.energen.cl/feedback/uuid", { method: "POST",
		headers: {
			"Authorization": `Bearer ${accessToken}`,
			"Accept": "application/json",
			"Content-Type": "application/json"
    	},
		body: JSON.stringify({
			param_nombre,param_cc,param_ej
		})
    });
    if (!response.ok) {
      throw new Error(`API error: ${response.status}`);
    }

	const apiResponse = await response.json();

	// Validar UUID
    if (!apiResponse || typeof apiResponse.uuid !== "string" || !apiResponse.uuid.trim()) {
        throw new Error("API error: UUID no recibida correctamente.");
    }
	return apiResponse.uuid;
}

async function insertWidget() {
  const status = document.getElementById("status");

  if (button.disabled) return;
  button.disabled = true;

  const startTime = Date.now();

  let uuid;
  try {
    //uuid = await api_request();
    uuid = await api_request_with_retry(60000);
  } catch (err) {
    console.error(err);
    status.textContent = 'Error: ' + err.message;
    // button.disabled = false;
	return
  } finally {

        // Ensure button stays disabled for at least 15 seconds
        const elapsed = Date.now() - startTime;
        const remaining = Math.max(0, 15000 - elapsed);

        setTimeout(() => {
            button.disabled = false;
        }, remaining);
  }

  const params = new URLSearchParams({
	uuid: uuid
  });

  let stars = "";

  for (let score = 1; score <= 5; score++) {
    const url = new URL(
      "https://api.energen.cl/feedback/submit"
    );

    url.search = new URLSearchParams({
      ...Object.fromEntries(params),
      score: String(score)
    }).toString();

    stars += `
      <a href="${url.toString()}"
         style="text-decoration:none;
                font-size:36px;
                color:#F5B400;"
         title="${score} estrella${score > 1 ? "s" : ""}">
        &#9733;
      </a>
    `;
  }

  const html = `
    <table role="presentation"
           cellpadding="0"
           cellspacing="0"
           border="0">
      <tr>
        <td style="font-family:Arial,sans-serif;
                   font-size:18px;
                   font-weight:bold;
                   padding-bottom:12px;">
          ¿Cómo evaluarías nuestro servicio?
        </td>
      </tr>
      <tr>
        <td>
          ${stars}
        </td>
      </tr>
      <tr>
        <td style="font-family:Arial,sans-serif;
                   font-size:12px;
                   color:#777;
                   padding-top:8px;">
          Selecciona una estrella.
        </td>
      </tr>
    </table>
  `;

  Office.context.mailbox.item.body.setSelectedDataAsync(
    html,
    {
      coercionType: Office.CoercionType.Html
    },
    result => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        status.textContent = "Widget insertado con exito";
      } else {
        status.textContent = "Error: " + result.error.message;
      }
    }
  );
}
