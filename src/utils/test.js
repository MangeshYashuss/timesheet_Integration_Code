const dirtyString =
  "{status=success, message=, output=[{MODULE=DEAL, DATA_TYPE=SBMS_SO_ID, SBMS_ID=-1, CRM_ID=6299618000078923012, CRM_DETAIL_ID=None}, {MODULE=DEAL, DATA_TYPE=SBMS_SO_NO, SBMS_ID=null, CRM_ID=6299618000078923012, CRM_DETAIL_ID=None}]}";

const fixedJson = dirtyString
  .replace(/([{\[,]\s*)(\w+)=/g, '$1"$2":') // Convert key= to "key":
  .replace(/=([^,\]}]+)/g, ":$1") // Just in case
  .replace(/:([a-zA-Z_]+)/g, ':"$1"') // Add quotes to string values
  .replace(/"null"/g, "null") // Unquote null
  .replace(/"None"/g, "null") // Replace None
  .replace(/:("?\s*")/g, ':""'); // Empty strings

const jsonObject = JSON.parse(fixedJson);
console.log(jsonObject);
