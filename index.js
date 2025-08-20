const fs = require("fs");
const csv = require("csv-parser");
const axios = require("axios");
const FormData = require("form-data");
const express = require("express");
const app = express();
const port = process.env.PORT || 3000;

// getToken(CLIENT_ID, CLIENT_SECRET, REFRESH_TOKEN)
//   .then((token) => {
//     console.log("Access Token:", token);
//   })
//   .catch((error) => {
//     console.error("Failed to fetch access token:", error);
//   });

app.listen(port, () => {
  console.log(`Server running on port ${port}`);
});
