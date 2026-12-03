Office.onReady(() => {
    await accessToken = authenticate()
    const response = await fetch("https://www.energen.cl/api/feedback/uuid", { method: "GET",
		headers: {
			"Authorization": `Bearer ${accessToken}`,
			"Accept": "application/json"
    	}
    });
    if (!response.ok) {
      throw new Error(`API error: ${response.status}`);
    }

	const decoder = new TextDecoder('utf-8');
	var api_resp = "";
	for await (const chunk of response.body) {
		api_resp += decoder.decode(chunk, { stream: true });
	}
	try { api_resp_j = JSON.parse(api_resp); } catch (err) { throw new Error('Error in JSON parsing of API response'); }
	uuid = api_resp_j.uuid;
    
    const button = document.getElementById("insertButton");
    button.disabled = false;
  
    button.addEventListener("click", insertWidget);
});

async function authenticate() {
    try {
        const accessToken = await Office.auth.getAccessToken({
            allowSignInPrompt: true,
            allowConsentPrompt: true
        });
        console.log("Autenticacion exitosa");

        return accessToken;
    } catch (error) {
        console.error("La autenticacion ha fallado:", error);
    }
}

function insertWidget() {
  const param1 = document.getElementById("param1").value.trim();
  const param2 = document.getElementById("param2").value.trim();
  const param3 = document.getElementById("param3").value.trim();

  const status = document.getElementById("status");

  const params = new URLSearchParams({
    token: param1,
    campaign: param2,
    customer: param3,
	uuid: uuid
  });

  let stars = "";

  for (let score = 1; score <= 5; score++) {
    const url = new URL(
      "https://energen.cl/api/feedback/submit"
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
          ¿Como evaluarías nuestro servicio?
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
