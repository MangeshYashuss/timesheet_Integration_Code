const axios = require("axios");

async function getToken(CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN) {
  try {
    var options = {
      method: "POST",
      url: "https://accounts.zoho.com.au/oauth/v2/token",
      params: {
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        grant_type: "refresh_token",
        refresh_token: REFRESH_TOKEN,
      },
    };
    const response = await axios.request(options);
    return response.data.access_token;
  } catch (error) {
    console.error("Error fetching token:", error);
  }
}

module.exports = { getToken };
