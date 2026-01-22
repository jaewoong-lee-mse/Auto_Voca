function getApiKey() {
  return PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
}

const OPENAI_API_KEY = getApiKey();
const OPENAI_URL = "https://api.openai.com/v1/responses";