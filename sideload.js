/**
 * Sideload script for Word desktop on Windows.
 * Registers the manifest via the Windows registry so Word can find it.
 * This avoids the "Invalid zip format" bug in office-addin-dev-settings.
 */

const path = require("path");
const fs = require("fs");
const { execSync } = require("child_process");

const manifestPath = path.resolve(__dirname, "manifest.xml");

if (!fs.existsSync(manifestPath)) {
  console.error("Error: manifest.xml not found at", manifestPath);
  process.exit(1);
}

// Read manifest to get the add-in ID
const manifestContent = fs.readFileSync(manifestPath, "utf8");
const idMatch = manifestContent.match(/<Id>([^<]+)<\/Id>/);
if (!idMatch) {
  console.error("Error: Could not find <Id> in manifest.xml");
  process.exit(1);
}
const addinId = idMatch[1];

// Create a shared catalog folder for the manifest
const catalogPath = path.resolve(__dirname, ".addin-catalog");
if (!fs.existsSync(catalogPath)) {
  fs.mkdirSync(catalogPath, { recursive: true });
}

// Copy manifest into the catalog folder
fs.copyFileSync(manifestPath, path.join(catalogPath, "manifest.xml"));
console.log(`Manifest copied to: ${catalogPath}`);

// Register the catalog folder in the Windows registry for Word
// Word looks at: HKCU\Software\Microsoft\Office\16.0\WEF\Developer\<addinId>
const regPath = `HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer`;

try {
  // Register the add-in manifest path directly
  execSync(
    `reg add "${regPath}\\${addinId}" /ve /t REG_SZ /d "${manifestPath}" /f`,
    { stdio: "pipe" }
  );
  console.log(`\nAdd-in registered successfully!`);
  console.log(`  ID: ${addinId}`);
  console.log(`  Manifest: ${manifestPath}`);
  console.log(`\nNext steps:`);
  console.log(`  1. Make sure the dev server is running: npm run dev-server`);
  console.log(`  2. Open Microsoft Word`);
  console.log(`  3. The "Bionic Reader" button should appear on the Home tab`);
  console.log(`  4. If not visible, go to Insert > My Add-ins > Developer Add-ins`);
} catch (err) {
  console.error("Failed to register add-in in registry:", err.message);
  console.log("\nTrying alternative registration...");

  // Alternative: register as a trusted catalog via the shared folder
  const trustedCatalogRegPath = `HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\TrustedCatalogs`;
  try {
    const catalogUrl = `file:///${catalogPath.replace(/\\/g, "/")}`;
    const catalogId = addinId.substring(0, 8);

    execSync(
      `reg add "${trustedCatalogRegPath}\\${catalogId}" /v Url /t REG_SZ /d "${catalogUrl}" /f`,
      { stdio: "pipe" }
    );
    execSync(
      `reg add "${trustedCatalogRegPath}\\${catalogId}" /v Flags /t REG_DWORD /d 1 /f`,
      { stdio: "pipe" }
    );
    console.log(`Trusted catalog registered at: ${catalogUrl}`);
    console.log(`\nNext steps:`);
    console.log(`  1. Make sure the dev server is running: npm run dev-server`);
    console.log(`  2. Open Microsoft Word`);
    console.log(`  3. Go to Insert > My Add-ins > Shared Folder`);
    console.log(`  4. Select "Bionic Reader for Word"`);
  } catch (err2) {
    console.error("Registry registration failed:", err2.message);
    console.log("\n--- Manual sideloading instructions ---");
    console.log("1. Run: npm run dev-server");
    console.log("2. Open Word > File > Options > Trust Center > Trust Center Settings");
    console.log("3. Go to 'Trusted Add-in Catalogs'");
    console.log(`4. Add this catalog URL: ${catalogPath}`);
    console.log("5. Check 'Show in Menu' and click OK");
    console.log("6. Restart Word");
    console.log("7. Go to Insert > My Add-ins > Shared Folder");
    console.log("8. Select 'Bionic Reader for Word'");
  }
}
