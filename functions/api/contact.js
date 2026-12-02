export async function onRequestPost({ request, env }) {
  const respond = (data, status = 200) =>
    Response.json(data, {
      status,
      headers: { "Cache-Control": "no-store" }
    });

  if (
    !env.CONTACT_TEST_KEY ||
    request.headers.get("X-Test-Key") !== env.CONTACT_TEST_KEY
  ) {
    return respond({ error: "Public submissions disabled" }, 403);
  }

  try {
    const tokenResponse = await fetch(
      `https://login.microsoftonline.com/${env.MICROSOFT_TENANT_ID}/oauth2/v2.0/token`,
      {
        method: "POST",
        body: new URLSearchParams({
          client_id: env.MICROSOFT_CLIENT_ID,
          client_secret: env.MICROSOFT_CLIENT_SECRET,
          scope: "https://graph.microsoft.com/.default",
          grant_type: "client_credentials"
        })
      }
    );

    if (!tokenResponse.ok) {
      return respond({
        error: "Microsoft authentication failed",
        status: tokenResponse.status
      }, 502);
    }

    const { access_token } = await tokenResponse.json();

    const message = {
      message: {
        subject: "TEST - Website Appointment Request",
        body: {
          contentType: "Text",
          content: [
            "New appointment request - TEST ONLY",
            "",
            "Name: Test Patient",
            "Telephone: 817-555-0100",
            "Email: Not provided",
            "Preferred office: Granbury",
            "Problem or need: Website delivery test.",
            "",
            "Texas Orthopedic & Spine"
          ].join("\n")
        },
        toRecipients: [
          {
            emailAddress: {
              address: env.CONTACT_RECIPIENT_EMAIL
            }
          }
        ]
      },
      saveToSentItems: true
    };

    const mailResponse = await fetch(
      `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(env.MICROSOFT_SENDER_EMAIL)}/sendMail`,
      {
        method: "POST",
        headers: {
          Authorization: `Bearer ${access_token}`,
          "Content-Type": "application/json"
        },
        body: JSON.stringify(message)
      }
    );

    if (!mailResponse.ok) {
      return respond({
        error: "Microsoft email delivery failed",
        status: mailResponse.status
      }, 502);
    }

    return respond({
      success: true,
      message: "Test email accepted by Microsoft"
    });

  } catch {
    return respond({
      error: "Unable to process request"
    }, 500);
  }
}
