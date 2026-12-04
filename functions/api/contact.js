
export async function onRequestPost({ request, env }) {
  const respond = (data, status = 200) => Response.json(data, {
    status, headers: { "Cache-Control": "no-store" }
  });

  const hosts = [
    "texasorthopedicandspine.com",
    "www.texasorthopedicandspine.com"
  ];

  try {
    if (env.CONTACT_FORM_ENABLED !== "true") {
      return respond({ error: "Online requests are not yet available." }, 503);
    }

    const origin = request.headers.get("Origin");

    if (!hosts.some(host => origin === `https://${host}`)) {
      return respond({ error: "Invalid origin" }, 403);
    }

    const raw = await request.text();

    if (raw.length > 10000) {
      return respond({ error: "Request too large" }, 413);
    }

    let data;

    try {
      data = JSON.parse(raw);
    } catch {
      return respond({ error: "Invalid request" }, 400);
    }

    if (!data || typeof data !== "object" || Array.isArray(data)) {
      return respond({ error: "Invalid request" }, 400);
    }

    const clean = (value, max) =>
      typeof value === "string" ? value.trim().slice(0, max) : "";

    const name = clean(data.name, 120);
    const phone = clean(data.phone, 40);
    const email = clean(data.email, 254);
    const location = clean(data.location, 80);
    const message = clean(data.message, 500);
    const token = clean(data.token, 2048);

    if (!name || !phone || !token) {
      return respond({ error: "Please complete the required fields." }, 400);
    }

    if (phone.replace(/\D/g, "").length < 10) {
      return respond({ error: "Please enter a valid telephone number." }, 400);
    }

    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return respond({ error: "Please enter a valid email address." }, 400);
    }

    if (location && !["No preference", "Granbury", "Jacksboro", "Midland"].includes(location)) {
      return respond({ error: "Invalid office location" }, 400);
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

    if (!verification.ok || !result.success || !hosts.includes(result.hostname)) {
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

    const practiceName = env.CONTACT_SENDER_NAME || "Texas Orthopedic & Spine";
    const office = location && location !== "No preference" ? location : "No office preference";

    const esc = value => String(value)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");

    const digits = phone.replace(/\D/g, "");
    const telHref = digits.length === 10 ? `+1${digits}` : (phone.startsWith("+") ? `+${digits}` : digits);

    const submitted = new Date().toLocaleString("en-US", {
      timeZone: "America/Chicago",
      dateStyle: "medium",
      timeStyle: "short"
    });

    const row = (label, value) => `
          <tr>
            <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;color:#6b7280;font-size:13px;width:150px;vertical-align:top;">${label}</td>
            <td style="padding:8px 12px;border-bottom:1px solid #e5e7eb;color:#111827;font-size:15px;">${value}</td>
          </tr>`;

    const html = `
      <div style="font-family:Segoe UI,Arial,sans-serif;max-width:640px;">
        <div style="background:#b91c1c;color:#ffffff;padding:12px 16px;font-size:16px;font-weight:600;">
          Priority: new patient appointment request
        </div>
        <p style="margin:16px 0 8px;color:#111827;font-size:15px;">
          A patient submitted the appointment form on texasorthopedicandspine.com. Please call them back.
        </p>
        <table style="border-collapse:collapse;width:100%;margin-top:8px;">
          ${row("Patient name", esc(name))}
          ${row("Telephone", `<a href="tel:${esc(telHref)}">${esc(phone)}</a>`)}
          ${row("Email", email ? `<a href="mailto:${esc(email)}">${esc(email)}</a>` : "Not provided")}
          ${row("Preferred office", esc(office))}
          ${row("Problem or need", message ? esc(message).replace(/\n/g, "<br>") : "Not provided")}
          ${row("Submitted", esc(submitted) + " (Central)")}
        </table>
        <p style="margin:16px 0 0;color:#6b7280;font-size:12px;">
          Sent by the ${esc(practiceName)} website appointment form.${email ? " Replying to this email will go to the patient." : ""}
        </p>
      </div>`;

    const mail = {
      message: {
        subject: `PRIORITY – New Patient Appointment Request – ${office}`,
        importance: "high",
        from: {
          emailAddress: {
            name: practiceName,
            address: env.MICROSOFT_SENDER_EMAIL
          }
        },
        ...(email ? { replyTo: [{ emailAddress: { name, address: email } }] } : {}),
        body: {
          contentType: "HTML",
          content: html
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
