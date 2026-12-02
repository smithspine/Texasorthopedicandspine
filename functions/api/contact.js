export async function onRequestPost({ request, env }) {
  const respond = (data, status = 200) =>
    Response.json(data, {
      status,
      headers: { "Cache-Control": "no-store" }
    });

  const allowedHosts = [
    "texasorthopedicandspine.com",
    "www.texasorthopedicandspine.com"
  ];

  try {
    const testMode = Boolean(env.CONTACT_TEST_KEY) && request.headers.get("X-Test-Key") === env.CONTACT_TEST_KEY;     if (env.CONTACT_FORM_ENABLED !== "true" && !testMode) {
      return respond({
        error: "Online requests are not yet available."
      }, 503);
    }

    const origin = request.headers.get("Origin");

    if (!allowedHosts.some(
      host => origin === `https://${host}`
    )) {
      return respond({ error: "Invalid origin" }, 403);
    }

    const raw = await request.text();

    if (raw.length > 10000) {
      return respond({ error: "Request too large" }, 413);
    }

    let data;

    try {
      const data = JSON.parse(raw); if (testMode) { data = { name: "Test Patient", phone: "817-555-0100", email: "", location: "Granbury", message: "TEST ONLY - Website verification", token: data.token }; } = Boolean(env.CONTACT_TEST_KEY) && request.headers.get("X-Test-Key") === env.CONTACT_TEST_KEY;     if (env.CONTACT_FORM_ENABLED !== "true" && !testMode) {
    } catch {
      return respond({ error: "Invalid request" }, 400);
    }

    const clean = (value, max) =>
      typeof value === "string"
        ? value.trim().slice(0, max)
        : "";

    const name = clean(data.name, 120);
    const phone = clean(data.phone, 40);
    const email = clean(data.email, 254);
    const location = clean(data.location, 80);
    const message = clean(data.message, 1000);
    const token = clean(data.token, 2048);

    if (!name || !phone || !token) {
      return respond({
        error: "Please complete the required fields."
      }, 400);
    }

    if (phone.replace(/\D/g, "").length < 10) {
      return respond({
        error: "Please enter a valid telephone number."
      }, 400);
    }

    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return respond({
        error: "Please enter a valid email address."
      }, 400);
    }

    const verification = await fetch(
      "https://challenges.cloudflare.com/turnstile/v0/siteverify",
      {
        method: "POST",
        body: new URLSearchParams({
          secret: env.TURNSTILE_SECRET_KEY,
          response: token
        })
      }
    );

    const result = await verification.json();

    if (
      !verification.ok ||
      !result.success ||
      !allowedHosts.includes(result.hostname)
    ) {
      return respond({
        error: "Security verification failed. Please try again."
      }, 403);
    }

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
        error: "Unable to send request. Please call our office."
      }, 502);
    }

    const { access_token } = await tokenResponse.json();

    const mail = {
      message: {
        subject: "New Website Appointment Request",
        body: {
          contentType: "Text",
          content: [
            "New appointment request",
            "",
            `Name: ${name}`,
            `Telephone: ${phone}`,
            `Email: ${email || "Not provided"}`,
            `Preferred office: ${location || "No preference"}`,
            `Problem or need: ${message || "Not provided"}`,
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
        body: JSON.stringify(mail)
      }
    );

    if (!mailResponse.ok) {
      return respond({
        error: "Unable to send request. Please call our office."
      }, 502);
    }

    return respond({
      success: true,
      message: "Your request has been submitted. Our office will contact you."
    });

  } catch {
    return respond({
      error: "Unable to process request. Please call our office."
    }, 500);
  }
}
