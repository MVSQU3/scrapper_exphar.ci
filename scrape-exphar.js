/**
 * Scraper Exphar CI - Annuaire des pharmaciens
 *
 * Prérequis :
 *   npm install puppeteer xlsx
 *
 * Usage :
 *   node scrape-exphar.js
 */

import puppeteer from "puppeteer";
import XLSX from "xlsx";
import path from "path";
import { fileURLToPath } from "url";
import { writeFileSync, readFileSync, existsSync } from "fs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const URL_ANNUAIRE = "https://exphar.ci/annuaire-des-pharmaciens/";
const SHEET_NAME = "Pharmacies";
const HEADERS = [
  "Nom",
  "Établissement", "Localisation",
  "Ville",
  "Pays",
  "Téléphone/Email",
];

// ─── SCRAPING ────────────────────────────────────────────────────────
async function scrapeExphar() {
  console.log("🚀 Lancement du navigateur...");
  const browser = await puppeteer.launch({
    headless: "new",
    args: ["--no-sandbox", "--disable-setuid-sandbox"],
  });
const page = await browser.newPage();
  await page.setViewport({ width: 1280, height: 800 });

  console.log("📄 Chargement de la page...");
  await page.goto(URL_ANNUAIRE, { waitUntil: "networkidle2", timeout: 60000 });
  await page.waitForSelector("table tbody tr td", { timeout: 30000 });

  // ── Étape 1 : Lire le nombre total d'entrées ──
  const infoText = await page.evaluate(() => {
    const info = document.querySelector(".dataTables_info");
    return info ? info.textContent : "";
  });
  console.log(`📋 DataTables info : "${infoText}"`);

  // Extraire le total (ex: "Affichage de 1 à 100 sur 1234 entrées")
  const totalMatch = infoText.match(/(\d[\d\s]*)\s*entr/i);
  const expectedTotal = totalMatch
    ? parseInt(totalMatch[1].replace(/\s/g, ""), 10)
    : null;
  if (expectedTotal) {
    console.log(`🎯 Total attendu : ${expectedTotal} entrées`);
  }

  // ── Étape 2 : Tenter d'afficher TOUT d'un coup ──
  // Méthode A : Injecter -1 dans le select (DataTables convention = "All")
  const showedAll = await page.evaluate(() => {
    const select = document.querySelector("select[name$='_length']");
    if (!select) return false;

    // Chercher une option "All" ou "-1"
    const allOption = [...select.options].find(
      (o) => o.value === "-1" || o.text.toLowerCase().includes("all") || o.text.toLowerCase().includes("tout")
    );
    if (allOption) {
      select.value = allOption.value;
      select.dispatchEvent(new Event("change", { bubbles: true }));
      return true;
    }

    // Sinon, injecter une option -1 (hack DataTables)
    const opt = document.createElement("option");
    opt.value = "-1";
    opt.text = "All";
    select.appendChild(opt);
    select.value = "-1";
    select.dispatchEvent(new Event("change", { bubbles: true }));
    return true;
  });

  if (showedAll) {
    console.log("⏳ Tentative d'affichage de toutes les entrées...");
    // Attendre le chargement complet (jusqu'à 30s pour 1000+ lignes)
    await new Promise((r) => setTimeout(r, 5000));

    // Vérifier si ça a marché
    const rowCount = await page.evaluate(
      () => document.querySelectorAll("table tbody tr").length
    );
    console.log(`  → ${rowCount} lignes visibles après "Show All"`);

    if (rowCount > 200) {
      // Ça a marché ! Récupérer tout d'un coup
      const allRows = await page.evaluate(() => {
        const trs = document.querySelectorAll("table tbody tr");
        return [...trs].map((tr) =>
          [...tr.querySelectorAll("td")].map((td) => td.textContent.trim())
        );
      });
      await browser.close();
      return dedup(allRows);
    }
  }

  // ── Étape 3 : Fallback — pagination page par page ──
  // Remettre à 100 par page
  await page.evaluate(() => {
    const select = document.querySelector("select[name$='_length']");
    if (select) {
      const opt100 = [...select.options].find((o) => o.value === "100");
      if (opt100) {
        select.value = "100";
        select.dispatchEvent(new Event("change", { bubbles: true }));
      }
    }
  });
  await new Promise((r) => setTimeout(r, 3000));

  console.log("\n📖 Pagination page par page...");
  let allRows = [];
  let pageNum = 1;
  let maxPages = 50; // sécurité

  while (pageNum <= maxPages) {
    // Attendre que le tableau soit chargé
    await page.waitForSelector("table tbody tr td", { timeout: 10000 });

    // Lire les lignes de la page courante
    const rows = await page.evaluate(() => {
      const trs = document.querySelectorAll("table tbody tr");
      return [...trs].map((tr) =>
        [...tr.querySelectorAll("td")].map((td) => td.textContent.trim())
      );
    });

    // Lire l'info de pagination
    const pageInfo = await page.evaluate(() => {
      const info = document.querySelector(".dataTables_info");
      return info ? info.textContent : "";
    });

    allRows.push(...rows);
    console.log(`  Page ${pageNum}: +${rows.length} lignes (total: ${allRows.length}) | ${pageInfo}`);

    // Vérifier le bouton "Suivant"
    // Essayer plusieurs sélecteurs DataTables courants
    const hasNext = await page.evaluate(() => {
      // Sélecteur classique
      let next = document.querySelector(".dataTables_paginate .next:not(.disabled)");
      if (next) { next.click(); return true; }

      // Sélecteur alternatif
      next = document.querySelector(".paginate_button.next:not(.disabled)");
      if (next) { next.click(); return true; }

      // Lien "Suivant" ou "Next"
      const links = document.querySelectorAll(".dataTables_paginate a, .dataTables_paginate button");
      for (const link of links) {
        const text = link.textContent.toLowerCase().trim();
        if (
          (text === "next" || text === "suivant" || text === "›" || text === "»") &&
          !link.classList.contains("disabled") &&
          !link.parentElement.classList.contains("disabled")
        ) {
          link.click();
          return true;
        }
      }

      return false;
    });

    if (!hasNext) {
      console.log("  → Dernière page atteinte.");
      break;
    }

    // Attendre le changement de page
    await new Promise((r) => setTimeout(r, 3000));
    pageNum++;
  }

  await browser.close();
  return dedup(allRows);
}

function dedup(rows) {
  const seen = new Set();
  const unique = rows.filter((row) => {
    if (!row || row.length === 0) return false;
    const key = `${row[0]}|${row[1]}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  console.log(`\n📊 Total : ${unique.length} pharmacies uniques`);
  return unique;
}

// ─── XLSX ────────────────────────────────────────────────────────────
function saveToXlsx(data) {
  const rows = [HEADERS, ...data];
  const ws = XLSX.utils.aoa_to_sheet(rows);

  ws["!cols"] = HEADERS.map((_, i) => {
    const maxLen = rows.reduce(
      (max, row) => Math.max(max, (row[i] || "").length),
      0
    );
    return { wch: Math.min(maxLen + 2, 45) };
  });

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, SHEET_NAME);

  const outPath = path.join(__dirname, "pharmacies-exphar.xlsx");
  XLSX.writeFile(wb, outPath);
  console.log(`\n📁 Fichier Excel : ${outPath}`);
  return outPath;
}

// ─── MAIN ────────────────────────────────────────────────────────────
async function main() {
  try {
    const data = await scrapeExphar();
    if (data.length === 0) {
      console.log("⚠️  Aucune donnée trouvée !");
      return;
    }
    saveToXlsx(data);
    console.log("\n🎉 Terminé !");
  } catch (err) {
    console.error("❌ Erreur :", err.message);
    process.exit(1);
  }
}

main();