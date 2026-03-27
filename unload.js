/**
 * Unregister the sideloaded add-in from the Windows registry.
 */

const path = require("path");
const fs = require("fs");
const { execSync } = require("child_process");

const manifestPath = path.resolve(__dirname, "manifest.xml");
const manifestContent = fs.readFileSync(manifestPath, "utf8");
const idMatch = manifestContent.match(/<Id>([^<]+)<\/Id>/);
if (!idMatch) {
  console.error("Error: Could not find <Id> in manifest.xml");
  process.exit(1);
}
const addinId = idMatch[1];
const regPath = `HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer\\${addinId}`;

try {
  execSync(`reg delete "${regPath}" /f`, { stdio: "pipe" });
  console.log(`Add-in ${addinId} unregistered successfully.`);
} catch {
  console.log("Add-in was not registered in developer key, checking trusted catalogs...");
}

const trustedCatalogRegPath = `HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs\\${addinId.substring(0, 8)}`;
try {
  execSync(`reg delete "${trustedCatalogRegPath}" /f`, { stdio: "pipe" });
  console.log("Trusted catalog entry removed.");
} catch {
  console.log("No trusted catalog entry found.");
}

console.log("Done. Restart Word to complete removal.");
