/**
 * Envoi d'invitations Amani Stock aux pharmacies
 *
 * Prérequis :
 *   npm install nodemailer xlsx
 *
 * Usage :
 *   node send-invitations.js --dry-run          # Prévisualiser sans envoyer
 *   node send-invitations.js                    # Envoyer pour de vrai
 *   node send-invitations.js --limit 10         # Envoyer aux 10 premiers
 *   node send-invitations.js --city ABIDJAN     # Filtrer par ville
 */

import nodemailer from "nodemailer";
import XLSX from "xlsx";
import path from "path";
import { fileURLToPath } from "url";
import { writeFileSync, readFileSync, existsSync } from "fs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

// ─── CONFIG ──────────────────────────────────────────────────────────
const CONFIG = {
  // Gmail SMTP — utilise un "Mot de passe d'application"
  // → https://myaccount.google.com/apppasswords
  smtp: {
    host: "smtp.gmail.com",
    port: 465,
    secure: true,
    auth: {
      user: process.env.GMAIL_USER || "paulkevinb.22@gmail.com",
      pass: process.env.GMAIL_APP_PASSWORD || "dutm mhdh mwbx dhra",
    },
  },

  // Expéditeur
  from: {
    name: "Amani Stock",
    address: process.env.GMAIL_USER || "paulkevinb.22@gmail.com",
  },

  // Fichier source
  xlsxPath: path.join(__dirname, "pharmacies-exphar.xlsx"),

  // Délai entre chaque mail (ms) — Gmail limite ~20 mails/sec
  delayMs: 3000,

  // Fichier de suivi (pour ne pas renvoyer aux mêmes)
  sentLogPath: path.join(__dirname, "sent-log.json"),
};

// ─── TEMPLATE EMAIL ──────────────────────────────────────────────────
function buildEmail(pharmacy) {
  const prenom = pharmacy.nom.split(" ").slice(-1)[0];
  const prenomCapitalized =
    prenom.charAt(0).toUpperCase() + prenom.slice(1).toLowerCase();

  const subject = `${pharmacy.etablissement} — Gérez vos stocks périssables sans stress`;

  const html = `
<!DOCTYPE html>
<html lang="fr">
<head><meta charset="UTF-8"></head>
<body style="margin:0;padding:0;background:#f5f5f0;font-family:Arial,Helvetica,sans-serif;">
  <table width="100%" cellpadding="0" cellspacing="0" style="background:#f5f5f0;padding:32px 0;">
    <tr><td align="center">
      <table width="600" cellpadding="0" cellspacing="0" style="background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,0.08);">

        <!-- Header -->
        <tr>
          <td style="background:linear-gradient(135deg,#1a1a2e 0%,#16213e 100%);padding:32px 40px;text-align:center;">
            <h1 style="color:#f59e0b;margin:0;font-size:28px;letter-spacing:1px;">AMANI STOCK</h1>
            <p style="color:#94a3b8;margin:8px 0 0;font-size:14px;">Gestion intelligente des stocks périssables</p>
          </td>
        </tr>

        <!-- Body -->
        <tr>
          <td style="padding:36px 40px;">
            <p style="font-size:16px;color:#1e293b;line-height:1.6;margin:0 0 16px;">
              Bonjour Dr ${prenomCapitalized},
            </p>

            <p style="font-size:15px;color:#475569;line-height:1.7;margin:0 0 16px;">
              En tant que responsable de la <strong>${pharmacy.etablissement}</strong> à <strong>${pharmacy.ville}</strong>,
              vous savez que les produits périmés représentent une perte financière directe pour votre officine.
              Entre les dates d'expiration à surveiller manuellement et le stress des inventaires,
              le suivi du cycle de vie des médicaments est un vrai casse-tête.
            </p>

            <p style="font-size:15px;color:#475569;line-height:1.7;margin:0 0 24px;">
              C'est pourquoi nous avons créé <strong>Amani Stock</strong>, une solution conçue spécialement
              pour les pharmacies. Elle vous aide à suivre vos médicaments par lot, anticiper les péremptions,
              sécuriser vos ventes et réduire les pertes, directement depuis votre smartphone ou votre ordinateur.
            </p>

            <table width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 24px;">
              <tr>
                <td style="padding:12px 16px;background:#fef3c7;border-radius:8px;margin-bottom:8px;">
                  <p style="margin:0;font-size:14px;color:#92400e;">
                    ⏰ <strong>Alertes d'expiration</strong> — Ne jetez plus jamais de stock périmé
                  </p>
                </td>
              </tr>
              <tr><td style="height:8px;"></td></tr>
              <tr>
                <td style="padding:12px 16px;background:#fef3c7;border-radius:8px;">
                  <p style="margin:0;font-size:14px;color:#92400e;">
                    📦 <strong>Logique FEFO automatique</strong> — Les premiers à expirer sortent en premier
                  </p>
                </td>
              </tr>
              <tr><td style="height:8px;"></td></tr>
              <tr>
                <td style="padding:12px 16px;background:#fef3c7;border-radius:8px;">
                  <p style="margin:0;font-size:14px;color:#92400e;">
                    🔄 <strong>Retours fournisseurs</strong> — Anticipez et suivez vos retours facilement
                  </p>
                </td>
              </tr>
              <tr><td style="height:8px;"></td></tr>
              <tr>
                <td style="padding:12px 16px;background:#fef3c7;border-radius:8px;">
                  <p style="margin:0;font-size:14px;color:#92400e;">
                    👥 <strong>Multi-utilisateurs</strong> — Gérant, pharmacien, préparateur, chacun son accès
                  </p>
                </td>
              </tr>
            </table>

            <p style="font-size:15px;color:#475569;line-height:1.7;margin:0 0 16px;">
              Aujourd'hui, plusieurs pharmacies continuent de gérer leurs dates de péremption sur papier
              ou à travers des fichiers Excel difficiles à maintenir. Amani Stock automatise ce suivi afin
              que vous puissiez consacrer davantage de temps à vos patients et à la gestion de votre officine.
            </p>

            <p style="font-size:15px;color:#475569;line-height:1.7;margin:0 0 24px;">
              Nous recherchons actuellement quelques pharmacies partenaires en Afrique de l'Ouest pour tester
              la solution dans des conditions réelles et recueillir leurs retours avant le lancement officiel.
            </p>

            <!-- CTA -->
            <table width="100%" cellpadding="0" cellspacing="0">
              <tr>
                <td align="center" style="padding:8px 0 24px;">
                  <a href="https://amanistock.com"
                     style="display:inline-block;background:#f59e0b;color:#1a1a2e;text-decoration:none;
                            padding:14px 36px;border-radius:8px;font-weight:bold;font-size:16px;
                            box-shadow:0 2px 8px rgba(245,158,11,0.3);">
                    👉 Devenir pharmacie pilote
                  </a>
                </td>
              </tr>
            </table>

            <p style="font-size:14px;color:#94a3b8;line-height:1.6;margin:0;text-align:center;">
              Aucune carte bancaire requise · Accompagnement à l'installation · Support WhatsApp dédié
            </p>
          </td>
        </tr>

        <!-- Footer -->
        <tr>
          <td style="background:#f8fafc;padding:24px 40px;border-top:1px solid #e2e8f0;">
            <p style="font-size:13px;color:#94a3b8;margin:0;text-align:center;">
              Amani Stock · Abidjan, Côte d'Ivoire<br>
              <a href="mailto:contact@amanistock.com" style="color:#f59e0b;text-decoration:none;">contact@amanistock.com</a>
            </p>
            <p style="font-size:11px;color:#cbd5e1;margin:12px 0 0;text-align:center;">
              Vous recevez ce mail car votre pharmacie est référencée dans l'annuaire Exphar CI.<br>
              <a href="#" style="color:#cbd5e1;">Se désinscrire</a>
            </p>
          </td>
        </tr>

      </table>
    </td></tr>
  </table>
</body>
</html>`;

  return { subject, html };
}

// ─── LECTURE XLSX ────────────────────────────────────────────────────
function readPharmacies() {
  const wb = XLSX.readFile(CONFIG.xlsxPath);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws);

  return rows
    .filter((r) => {
      const email = r["Téléphone/Email"] || r["T\u00e9l\u00e9phone/Email"] || "";
      return email.includes("@");
    })
    .map((r) => ({
      nom: r["Nom"] || "",
      etablissement: r["Établissement"] || r["\u00c9tablissement"] || "",
      localisation: r["Localisation"] || "",
      ville: r["Ville"] || "",
      pays: r["Pays"] || "",
      email: (r["Téléphone/Email"] || r["T\u00e9l\u00e9phone/Email"] || "").trim(),
    }));
}

// ─── SUIVI DES ENVOIS ───────────────────────────────────────────────
function loadSentLog() {
  if (existsSync(CONFIG.sentLogPath)) {
    return JSON.parse(readFileSync(CONFIG.sentLogPath, "utf-8"));
  }
  return { sent: [], failed: [] };
}

function saveSentLog(log) {
  writeFileSync(CONFIG.sentLogPath, JSON.stringify(log, null, 2));
}

// ─── ENVOI ──────────────────────────────────────────────────────────
async function main() {
  const args = process.argv.slice(2);
  const dryRun = args.includes("--dry-run");
  const limitIdx = args.indexOf("--limit");
  const limit = limitIdx !== -1 ? parseInt(args[limitIdx + 1], 10) : Infinity;
  const cityIdx = args.indexOf("--city");
  const cityFilter = cityIdx !== -1 ? args[cityIdx + 1].toUpperCase() : null;

  let pharmacies = readPharmacies();
  console.log(`📋 ${pharmacies.length} pharmacies avec email trouvées`);

  // Filtrer par ville
  if (cityFilter) {
    pharmacies = pharmacies.filter((p) =>
      p.ville.toUpperCase().includes(cityFilter)
    );
    console.log(`🏙️  Filtre ville "${cityFilter}" : ${pharmacies.length} pharmacies`);
  }

  // Exclure les déjà envoyés
  const log = loadSentLog();
  const alreadySent = new Set(log.sent);
  pharmacies = pharmacies.filter((p) => !alreadySent.has(p.email));
  console.log(`📬 ${pharmacies.length} nouveaux destinataires (${alreadySent.size} déjà contactés)`);

  // Appliquer la limite
  pharmacies = pharmacies.slice(0, limit);

  if (pharmacies.length === 0) {
    console.log("✅ Rien à envoyer !");
    return;
  }

  if (dryRun) {
    console.log(`\n🧪 MODE DRY-RUN — Prévisualisation de ${pharmacies.length} mails :\n`);
    pharmacies.forEach((p, i) => {
      const { subject } = buildEmail(p);
      console.log(`  ${i + 1}. ${p.email} — ${subject}`);
    });

    // Sauvegarder un aperçu HTML du premier mail
    const preview = buildEmail(pharmacies[0]);
    const previewPath = path.join(__dirname, "preview-email.html");
    writeFileSync(previewPath, preview.html);
    console.log(`\n👁️  Aperçu HTML sauvegardé : ${previewPath}`);
    return;
  }

  // Vérifier la config SMTP
  if (
    CONFIG.smtp.auth.user === "ton-email@gmail.com" ||
    CONFIG.smtp.auth.pass === "xxxx xxxx xxxx xxxx"
  ) {
    console.error("❌ Configure d'abord GMAIL_USER et GMAIL_APP_PASSWORD !");
    console.error("   GMAIL_USER=xxx GMAIL_APP_PASSWORD=xxx node send-invitations.js");
    process.exit(1);
  }

  // Créer le transporteur
  const transporter = nodemailer.createTransport(CONFIG.smtp);
  await transporter.verify();
  console.log("✅ Connexion SMTP OK\n");

  let sentCount = 0;
  let failCount = 0;

  for (let i = 0; i < pharmacies.length; i++) {
    const p = pharmacies[i];
    const { subject, html } = buildEmail(p);

    try {
      await transporter.sendMail({
        from: `"${CONFIG.from.name}" <${CONFIG.from.address}>`,
        to: p.email,
        subject,
        html,
      });

      sentCount++;
      log.sent.push(p.email);
      console.log(`  ✅ ${i + 1}/${pharmacies.length} → ${p.email}`);
    } catch (err) {
      failCount++;
      log.failed.push({ email: p.email, error: err.message, date: new Date().toISOString() });
      console.log(`  ❌ ${i + 1}/${pharmacies.length} → ${p.email} : ${err.message}`);
    }

    saveSentLog(log);

    // Pause entre chaque envoi
    if (i < pharmacies.length - 1) {
      await new Promise((r) => setTimeout(r, CONFIG.delayMs));
    }
  }

  console.log(`\n🎉 Terminé ! ${sentCount} envoyés, ${failCount} échoués.`);
  console.log(`📄 Log : ${CONFIG.sentLogPath}`);
}

main();