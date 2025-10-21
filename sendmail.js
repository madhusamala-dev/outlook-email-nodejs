const axios = require("axios");
require("dotenv").config();

// Example: Function to get a fresh access token using refresh token
async function getAccessToken() {
  const url = `https://login.microsoftonline.com/${process.env.TENANT_ID}/oauth2/v2.0/token`;

  const params = new URLSearchParams({
    client_id: process.env.CLIENT_ID,
    client_secret: process.env.CLIENT_SECRET,
    scope: "https://graph.microsoft.com/.default offline_access",
    grant_type: "refresh_token",
    refresh_token: process.env.REFRESH_TOKEN,
    redirect_uri: process.env.REDIRECT_URI,
  });

  const response = await axios.post(url, params);
  return response.data.access_token;
}

// Function to send email via Microsoft Graph API
async function sendEmailGraph({ to, subject, body }) {
  const accessToken = await getAccessToken(); // get fresh access token
  console.log("Access Token:", accessToken);
  const message = {
    message: {
      subject: subject,
      body: {
        contentType: "HTML",
        content: body,
      },
      toRecipients: [{ emailAddress: { address: to } }],
      from: {
        emailAddress: { address: "madhu@accreditpro.in" },
      },
      sender: {
        emailAddress: { address: "madhu@accreditpro.in" },
      },
    },
    saveToSentItems: true,
  };

  try {
    await axios.post("https://graph.microsoft.com/v1.0/me/sendMail", message, {
      headers: {
        Authorization: `Bearer ${accessToken}`,
        "Content-Type": "application/json",
      },
    });
    console.log("✅ Email sent successfully via Graph API");
  } catch (err) {
    console.error(
      "❌ Error sending email via Graph API:",
      err.response?.data || err
    );
  }
}

// Call the function with example data
(async () => {
  await sendEmailGraph({
    to: "madhusamala.trainer@gmail.com",
    subject: "Test Email from AccreditPro",
    body: `
      <h2>Hello Madhu,</h2>
      <p>This is a test email sent securely using Microsoft Graph API and OAuth2.</p>
      <p>✅ Your email sending setup is working!</p>
      <p>Best regards,<br>AccreditPro Team</p>
    `,
  });
})();
