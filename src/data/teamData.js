const DATA_URL = `${import.meta.env.BASE_URL}data/team-data.json`;
// BASE_URL already includes /hiqc-webapp/ in Pages builds because you set base in vite.config.js

export async function loadTeamData({ bustCache = true } = {}) {
  const url = bustCache ? `${DATA_URL}?t=${Date.now()}` : DATA_URL;

  const res = await fetch(url, {
    method: "GET",
    cache: "no-store",
  });

  if (!res.ok) {
    throw new Error(`Failed to load team data: ${res.status} ${res.statusText}`);
  }

  return await res.json();
}

/**
 * This DOES NOT save to GitLab automatically (no tokens in browser).
 * It downloads a JSON file that a team member will commit to GitLab.
 */
export function downloadTeamDataJson(data, filename = "team-data.json") {
  const pretty = JSON.stringify(
    {
      ...data,
      updatedAt: new Date().toISOString(),
    },
    null,
    2
  );

  const blob = new Blob([pretty], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(a.href);
}

export async function importTeamDataFromFile(file) {
  const text = await file.text();
  const json = JSON.parse(text);

  // Minimal guardrails
  if (!json || typeof json !== "object") throw new Error("Invalid JSON.");
  if (!("records" in json) || !Array.isArray(json.records)) {
    throw new Error("Invalid format: expected { records: [] }");
  }
  if (!("schemaVersion" in json)) {
    json.schemaVersion = 1;
  }
  if (!("updatedAt" in json)) {
    json.updatedAt = new Date().toISOString();
  }

  return json;
}
