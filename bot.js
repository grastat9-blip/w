const {
  Client, GatewayIntentBits, REST, Routes,
  SlashCommandBuilder, EmbedBuilder, ActionRowBuilder,
  ButtonBuilder, ButtonStyle, ModalBuilder, TextInputBuilder, TextInputStyle,
  PermissionsBitField,
} = require('discord.js');
const fs = require('fs');
const path = require('path');
const { google } = require('googleapis');
const pdfParseLib = require('pdf-parse');
const pdfParse = pdfParseLib.default || pdfParseLib;

// ════════════════════════════════════════════════════════════
//  GOOGLE SHEETS CONFIG
// ════════════════════════════════════════════════════════════
const SHEET_ID = '1UmCBpbY9ISpBVKBU74teaIQY6LjktECWhpaMIIO3gww';
const SHEET_NAME = 'Feuille 1'; // nom de l'onglet dans ton sheet
const CREDENTIALS_PATH = path.join(__dirname, 'credentials.json');

async function getSheetsClient() {
  const auth = new google.auth.GoogleAuth({
    keyFile: CREDENTIALS_PATH,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  const authClient = await auth.getClient();
  return google.sheets({ version: 'v4', auth: authClient });
}

// Incrémente le compteur dans Feuille 1 ET ajoute le lien de l'avis dans l'onglet de l'entreprise.
// Si l'onglet n'existe pas, il est créé automatiquement.
async function incrementSheetCounter(lienEntreprise, lienAvis, nomEntreprise) {
  try {
    const sheets = await getSheetsClient();

    // ── 1. Feuille 1 : incrémenter le compteur ──────────────
    const res = await sheets.spreadsheets.values.get({
      spreadsheetId: SHEET_ID,
      range: `${SHEET_NAME}!A:D`,
    });
    const rows = res.data.values || [];
    const rowIndex = rows.findIndex(row => row[1] && row[1].trim() === lienEntreprise.trim());

    if (rowIndex === -1) {
      const newRow = ['(nouveau)', lienEntreprise, 1, new Date().toLocaleDateString('fr-FR')];
      await sheets.spreadsheets.values.append({
        spreadsheetId: SHEET_ID,
        range: `${SHEET_NAME}!A:D`,
        valueInputOption: 'USER_ENTERED',
        insertDataOption: 'INSERT_ROWS',
        requestBody: { values: [newRow] },
      });
      console.log(`✅ Sheets Feuille1: nouvelle ligne créée pour ${lienEntreprise}`);
    } else {
      const currentVal = parseInt(rows[rowIndex][2]) || 0;
      const newVal = currentVal + 1;
      await sheets.spreadsheets.values.update({
        spreadsheetId: SHEET_ID,
        range: `${SHEET_NAME}!C${rowIndex + 1}`,
        valueInputOption: 'RAW',
        requestBody: { values: [[newVal]] },
      });
      console.log(`✅ Sheets Feuille1: compteur mis à jour ligne ${rowIndex + 1} → ${newVal}`);
    }

    // ── 2. Onglet entreprise : créer si absent, puis ajouter le lien de l'avis ──
    if (lienAvis && nomEntreprise) {
      // Récupérer la liste des onglets existants
      const spreadsheet = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
      const existingSheets = spreadsheet.data.sheets.map(s => s.properties.title);

      if (!existingSheets.includes(nomEntreprise)) {
        // Créer l'onglet
        await sheets.spreadsheets.batchUpdate({
          spreadsheetId: SHEET_ID,
          requestBody: {
            requests: [{
              addSheet: {
                properties: { title: nomEntreprise },
              },
            }],
          },
        });
        // Ajouter l'en-tête
        await sheets.spreadsheets.values.update({
          spreadsheetId: SHEET_ID,
          range: `${nomEntreprise}!A1:C1`,
          valueInputOption: 'USER_ENTERED',
          requestBody: { values: [['Date', 'Lien avis posté', 'Utilisateur Discord']] },
        });
        console.log(`✅ Sheets: onglet "${nomEntreprise}" créé.`);
      }

      // Ajouter le lien de l'avis dans l'onglet
      await sheets.spreadsheets.values.append({
        spreadsheetId: SHEET_ID,
        range: `${nomEntreprise}!A:C`,
        valueInputOption: 'USER_ENTERED',
        insertDataOption: 'INSERT_ROWS',
        requestBody: { values: [[new Date().toLocaleDateString('fr-FR'), lienAvis, '']] },
      });
      console.log(`✅ Sheets: lien avis ajouté dans l'onglet "${nomEntreprise}".`);
    }

    return true;
  } catch (e) {
    console.error('❌ Erreur Google Sheets:', e.message);
    return false;
  }
}

// ════════════════════════════════════════════════════════════
//  IMPORT PDF — système "3 jours"
//  Les PDFs uploadés sont stockés dans pdfStore.json sous la forme :
//  [{ entreprise, avis: [{texte, lien}], curseur: 0, lastPush: "YYYY-MM-DD" }, ...]
//  Toutes les 3 jours, le planificateur appelle pushDailyAvis() qui prend
//  le prochain avis de chaque PDF et le met dans le stock.
// ════════════════════════════════════════════════════════════



// Parse le PDF et retourne un tableau d'avis { texte, lien }
async function parsePdfAvis(pdfBuffer) {
  const data = await pdfParse(pdfBuffer);
  const text = data.text;
  const avisListe = [];

  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);
  let currentLien = null;

  for (const line of lines) {
    if (line.startsWith('http')) {
      currentLien = line.trim();
      continue;
    }
    if (currentLien) {
      const match = line.match(/^\d+\.\s+(.+)/);
      if (match) {
        const texte = match[1].trim();
        if (texte.length > 20) {
          avisListe.push({ texte, lien: currentLien });
        }
      }
    }
  }
  return avisListe;
}

// Importe un PDF dans le pdfStore (ne touche PAS au stock directement)
async function importPdfToStore(buffer, nomFichier) {
  const avisListe = await parsePdfAvis(buffer);
  if (avisListe.length === 0) return { parsed: 0, stored: false };

  const store = getPdfStore();
  // Déduplication : si un PDF avec le même nom existe déjà, on l'écrase
  const existingIdx = store.findIndex(e => e.entreprise === nomFichier);
  const entry = {
    entreprise: nomFichier,
    avis: avisListe,
    curseur: 0,
    lastPush: null, // null = jamais poussé
  };
  if (existingIdx >= 0) {
    store[existingIdx] = entry;
  } else {
    store.push(entry);
  }
  savePdfStore(store);
  return { parsed: avisListe.length, stored: true };
}

// Appelé automatiquement toutes les 3 jours :
// pousse 1 avis de chaque PDF dans le stock
function pushDailyAvis() {
  const store = getPdfStore();
  const today = new Date().toISOString().slice(0, 10);
  let pushed = 0;

  for (const entry of store) {
    if (entry.curseur >= entry.avis.length) continue; // PDF épuisé

    const avis = entry.avis[entry.curseur];
    // Vérifier qu'il n'est pas déjà dans le stock
    const stock = getStock();
    const existe = stock.some(a => a.texte.trim() === avis.texte.trim());
    if (!existe) {
      addAvis({ texte: avis.texte, lien: avis.lien });
      pushed++;
    }
    entry.curseur++;
    entry.lastPush = today;
  }

  savePdfStore(store);
  console.log(`🔄 Push automatique (3j) : ${pushed} avis ajouté(s) au stock depuis les PDFs.`);
  return pushed;
}

// ════════════════════════════════════════════════════════════
//  CONFIG
// ════════════════════════════════════════════════════════════
const TOKEN = process.env.TOKEN;
const GUILD_ID         = '1491877361791144066';
const ADMIN_IDS = ['939985288166539367', '1476264376578080838'];
const VERIFIED_ROLE_ID = '1492997459373195355';
const PROOF_CHANNEL_ID = '1493313201989877862';
const REWARD_AMOUNT    = 50; // centimes

// ════════════════════════════════════════════════════════════
//  STORAGE (JSON)
// ════════════════════════════════════════════════════════════
const DATA_DIR   = path.join(__dirname, 'data');
const STOCK_PATH = path.join(DATA_DIR, 'stock.json');
const USERS_PATH = path.join(DATA_DIR, 'users.json');
const PDF_STORE_PATH = path.join(DATA_DIR, 'pdfStore.json');

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
if (!fs.existsSync(STOCK_PATH)) fs.writeFileSync(STOCK_PATH, '[]');
if (!fs.existsSync(USERS_PATH)) fs.writeFileSync(USERS_PATH, '[]');
if (!fs.existsSync(PDF_STORE_PATH)) fs.writeFileSync(PDF_STORE_PATH, '[]');

function getPdfStore()   { try { return JSON.parse(fs.readFileSync(PDF_STORE_PATH, 'utf-8')); } catch { return []; } }
function savePdfStore(s) { fs.writeFileSync(PDF_STORE_PATH, JSON.stringify(s, null, 2)); }

function readJSON(p)    { try { return JSON.parse(fs.readFileSync(p, 'utf-8')); } catch { return []; } }
function writeJSON(p,d) { fs.writeFileSync(p, JSON.stringify(d, null, 2)); }

function getStock()   { return readJSON(STOCK_PATH); }
function saveStock(s) { writeJSON(STOCK_PATH, s); }
function getUsers()   { return readJSON(USERS_PATH); }
function saveUsers(u) { writeJSON(USERS_PATH, u); }

function getUser(userId) {
  const users = getUsers();
  let u = users.find(u => u.id === userId);
  if (!u) { u = { id: userId, balance: 0, avis: [] }; users.push(u); saveUsers(users); }
  return u;
}
function saveUser(userData) {
  const users = getUsers();
  const i = users.findIndex(u => u.id === userData.id);
  if (i >= 0) users[i] = userData; else users.push(userData);
  saveUsers(users);
}
function addAvis({ texte, lien }) {
  const s = getStock();
  const id = s.length > 0 ? Math.max(...s.map(a => a.id)) + 1 : 1;
  s.push({ id, texte, lien, disponible: true });
  saveStock(s);
  return id;
}
function getAvailableAvis() { return getStock().filter(a => a.disponible); }
function markAvisUnavailable(id) {
  const s = getStock(); const a = s.find(a => a.id === id);
  if (a) { a.disponible = false; saveStock(s); }
}
function markAvisAvailable(id) {
  const s = getStock(); const a = s.find(a => a.id === id);
  if (a) { a.disponible = true; saveStock(s); }
}
function deleteAvis(id) {
  const s = getStock();
  const idx = s.findIndex(a => a.id === id);
  if (idx === -1) return false;
  s.splice(idx, 1);
  saveStock(s);
  return true;
}
function assignAvisToUser(userId, avisStock) {
  const u = getUser(userId);
  const today = new Date().toISOString().slice(0, 10);
  u.avis.push({ id: avisStock.id, texte: avisStock.texte, lien: avisStock.lien, status: 'en cours', date: today });
  saveUser(u);
  markAvisUnavailable(avisStock.id);
}
function aDejaFaitAvisAujourdhui(userId) {
  const u = getUser(userId);
  const today = new Date().toISOString().slice(0, 10);
  return u.avis.some(a => a.date === today);
}
function validateAvis(userId, avisId, result) {
  const users = getUsers();
  const u = users.find(u => u.id === userId);
  if (!u) return false;
  const a = u.avis.find(a => a.id === avisId);
  if (!a) return false;
  a.status = result;
  if (result === 'validé') u.balance += REWARD_AMOUNT;
  else markAvisAvailable(avisId);
  saveUsers(users);
  return true;
}
function resetBalance(userId) {
  const users = getUsers();
  const u = users.find(u => u.id === userId);
  if (u) { u.balance = 0; saveUsers(users); }
}
function setBalance(userId, amount) {
  const users = getUsers();
  const u = users.find(u => u.id === userId);
  if (!u) return false;
  u.balance = amount;
  saveUsers(users);
  return true;
}
function annulerAvisEnCours(userId) {
  const users = getUsers();
  const u = users.find(u => u.id === userId);
  if (!u) return false;
  const a = u.avis.find(a => a.status === 'en cours');
  if (!a) return false;
  a.status = 'refusé';
  markAvisAvailable(a.id);
  saveUsers(users);
  return true;
}

// ─── Trouver le ticket d'un user ───────────────────────────
function findTicket(guild, userId) {
  return guild.channels.cache.find(ch => {
    if (ch.type !== 0) return false;
    const perms = ch.permissionOverwrites.cache.get(userId);
    return perms && perms.allow.has(PermissionsBitField.Flags.SendMessages);
  }) || null;
}

// ════════════════════════════════════════════════════════════
//  EMBEDS
// ════════════════════════════════════════════════════════════
const C = { primary: 0x5865F2, success: 0x57F287, danger: 0xED4245, warning: 0xFEE75C, info: 0xEB459E };

function dashboardEmbed(u, du) {
  const bal = (u.balance / 100).toFixed(2);
  return new EmbedBuilder().setColor(C.primary)
    .setAuthor({ name: du.username, iconURL: du.displayAvatarURL() })
    .setTitle('📊 Mon Dashboard Avis')
    .setDescription('Utilise les boutons ci-dessous pour naviguer.')
    .addFields(
      { name: '💰 Balance',  value: `**${bal} €**`,                                          inline: true },
      { name: '✅ Validés',  value: `**${u.avis.filter(a=>a.status==='validé').length}**`,   inline: true },
      { name: '⏳ En cours', value: `**${u.avis.filter(a=>a.status==='en cours').length}**`, inline: true },
      { name: '❌ Refusés',  value: `**${u.avis.filter(a=>a.status==='refusé').length}**`,   inline: true },
      { name: '📋 Total',    value: `**${u.avis.length}**`,                                  inline: true },
    )
    .setFooter({ text: 'Avis Cash Bot • Dashboard' }).setTimestamp();
}

function mesAvisEmbed(u, du) {
  const list = u.avis.slice(-10);
  const desc = list.length === 0 ? '*Aucun avis pour le moment.*'
    : list.map(a => {
        const e = a.status==='validé'?'✅':a.status==='refusé'?'❌':'⏳';
        return `${e} **Avis #${a.id}** — \`${a.status}\``;
      }).join('\n');
  return new EmbedBuilder().setColor(C.info)
    .setAuthor({ name: du.username, iconURL: du.displayAvatarURL() })
    .setTitle('📄 Mes Avis').setDescription(desc)
    .setFooter({ text: 'Avis Cash Bot • Mes Avis' }).setTimestamp();
}

function avisAssignéEmbed(avis) {
  return new EmbedBuilder().setColor(C.success)
    .setTitle('📝 Nouvel Avis Assigné !')
    .setDescription("Poste cet avis sur Google Maps, puis **colle le lien direct de ton avis** dans ce salon comme preuve.")
    .addFields(
      { name: '📝 Texte à poster', value: '```' + avis.texte + '```' },
      { name: '🔗 Lien de la page entreprise', value: avis.lien },
      { name: '💡 Comment trouver le lien de ton avis ?', value: "Une fois l'avis posté, clique sur les 3 points à côté de ton avis → **Partager** → copie le lien et colle-le ici." },
    )
    .setFooter({ text: `Avis #${avis.id} • En attente du lien de ton avis` }).setTimestamp();
}

function preuveEmbed(du, avis, lienAvis) {
  return new EmbedBuilder().setColor(C.warning)
    .setTitle('🔗 Nouvelle Preuve à Valider')
    .setDescription(`Preuve envoyée par <@${du.id}> pour l'avis **#${avis.id}**`)
    .addFields(
      { name: "📝 Texte de l'avis", value: avis.texte.slice(0, 200) },
      { name: '🏢 Lien entreprise',  value: avis.lien },
      { name: "✍️ Lien avis posté",  value: lienAvis },
    )
    .setFooter({ text: `UserID: ${du.id} • AvisID: ${avis.id}` }).setTimestamp();
}

function adminPanelEmbed() {
  return new EmbedBuilder().setColor(C.danger)
    .setTitle('👑 Panel Administrateur')
    .setDescription('Sélectionne une section via les boutons.')
    .addFields(
      { name: '📦 Stock',        value: 'Avis disponibles / pris',  inline: true },
      { name: '👥 Utilisateurs', value: 'Balances et stats',        inline: true },
      { name: '⏳ En cours',     value: 'Qui a pris quoi',          inline: true },
      { name: '✏️ Modifier',     value: 'Solde ou avis d\'un user', inline: true },
    )
    .setFooter({ text: 'Avis Cash Bot • Admin' }).setTimestamp();
}

function stockEmbed(stock) {
  const dispos = stock.filter(a => a.disponible);
  const pris   = stock.filter(a => !a.disponible);
  let dDesc = dispos.length > 0 ? dispos.map(a=>`✅ **#${a.id}** — ${a.texte.slice(0,50)}`).join('\n') : '*Aucun disponible.*';
  let pDesc = pris.length > 0   ? pris.map(a=>`🔒 **#${a.id}** — ${a.texte.slice(0,50)}`).join('\n')   : '*Aucun en cours.*';
  if (dDesc.length > 1000) dDesc = dDesc.slice(0, 997) + '...';
  if (pDesc.length > 1000) pDesc = pDesc.slice(0, 997) + '...';
  return new EmbedBuilder().setColor(C.primary)
    .setTitle('📦 Stock des Avis')
    .addFields(
      { name: `✅ Disponibles (${dispos.length})`, value: dDesc },
      { name: `🔒 Pris (${pris.length})`,          value: pDesc },
    )
    .setDescription('💡 Utilise **Supprimer un avis** pour retirer un avis du stock par son ID.')
    .setFooter({ text: `Total : ${stock.length} avis` }).setTimestamp();
}

function usersEmbed(users) {
  if (users.length === 0)
    return new EmbedBuilder().setColor(C.info).setTitle('👥 Utilisateurs').setDescription('*Aucun utilisateur.*').setTimestamp();
  const sorted = [...users].sort((a, b) => b.balance - a.balance).slice(0, 15);
  const desc = sorted.map((u, i) => {
    const bal = (u.balance / 100).toFixed(2);
    const v   = u.avis.filter(a => a.status === 'validé').length;
    return `**${i+1}.** <@${u.id}> — 💰 **${bal}€** | ✅ ${v}/${u.avis.length}`;
  }).join('\n');
  return new EmbedBuilder().setColor(C.info)
    .setTitle('👥 Classement Utilisateurs').setDescription(desc)
    .setFooter({ text: `${users.length} utilisateur(s)` }).setTimestamp();
}

function avisEnCoursEmbed(users) {
  const lignes = [];
  for (const u of users)
    for (const a of u.avis.filter(a => a.status === 'en cours'))
      lignes.push(`👤 <@${u.id}> — **Avis #${a.id}** : ${a.texte.slice(0, 50)}...`);
  const desc = lignes.length > 0 ? lignes.join('\n') : '*Aucun avis en cours.*';
  return new EmbedBuilder().setColor(C.warning)
    .setTitle('⏳ Avis en cours').setDescription(desc.slice(0, 4000))
    .setFooter({ text: `${lignes.length} avis en cours` }).setTimestamp();
}

function retraitEmbed(u, du) {
  const bal = (u.balance / 100).toFixed(2);
  return new EmbedBuilder().setColor(C.warning)
    .setTitle('💸 Demande de Retrait')
    .setDescription(`<@${du.id}> souhaite retirer **${bal} €**.`)
    .addFields({ name: 'Balance actuelle', value: `**${bal} €**` })
    .setFooter({ text: 'Avis Cash Bot • Retrait' }).setTimestamp();
}

function retraitTicketEmbed(du, bal) {
  return new EmbedBuilder().setColor(C.warning)
    .setTitle('💸 Demande de Retrait')
    .setDescription(`<@${du.id}> demande à retirer **${bal} €**.\nConfirme le paiement en cliquant sur le bouton.`)
    .setFooter({ text: 'Admin : clique sur Paiement effectué une fois payé' }).setTimestamp();
}

function ok(t)  { return new EmbedBuilder().setColor(C.success).setDescription(`✅ ${t}`); }
function err(t) { return new EmbedBuilder().setColor(C.danger).setDescription(`❌ ${t}`); }

// ════════════════════════════════════════════════════════════
//  BUTTONS
// ════════════════════════════════════════════════════════════
function row(...btns) { return new ActionRowBuilder().addComponents(...btns); }
function btn(id, label, style) { return new ButtonBuilder().setCustomId(id).setLabel(label).setStyle(style); }

const backDash  = () => row(btn('btn_back_dashboard', '⬅️ Retour Dashboard', ButtonStyle.Secondary));
const backAdmin = () => row(btn('admin_back', '⬅️ Retour Panel', ButtonStyle.Secondary));

function dashboardButtons() {
  return row(
    btn('btn_prendre_avis', '📸 Prendre un avis', ButtonStyle.Primary),
    btn('btn_mes_avis',     '📄 Mes avis',        ButtonStyle.Secondary),
    btn('btn_retirer',      '💸 Retirer',          ButtonStyle.Success),
  );
}
function adminPanelButtons() {
  return new ActionRowBuilder().addComponents(
    btn('admin_stock',    '📦 Stock',        ButtonStyle.Primary),
    btn('admin_users',    '👥 Utilisateurs', ButtonStyle.Secondary),
    btn('admin_en_cours', '⏳ En cours',     ButtonStyle.Primary),
    btn('admin_modifier', '✏️ Modifier',     ButtonStyle.Danger),
  );
}
function validationButtons(userId, avisId) {
  return row(
    btn(`approve_${userId}_${avisId}`, '✅ Valider', ButtonStyle.Success),
    btn(`reject_${userId}_${avisId}`,  '❌ Refuser', ButtonStyle.Danger),
  );
}
function retraitButtons(userId) {
  return row(
    btn(`retrait_confirm_${userId}`, '✅ Confirmer le retrait', ButtonStyle.Success),
    btn('btn_back_dashboard',        '❌ Annuler',              ButtonStyle.Danger),
  );
}
function payerButton(userId) {
  return row(btn(`payer_${userId}`, '✅ Paiement effectué', ButtonStyle.Success));
}
function modifierAdminButtons() {
  return row(
    btn('admin_modif_solde',      '💰 Modifier le solde',     ButtonStyle.Primary),
    btn('admin_modif_avis_annul', '🗑️ Annuler avis en cours', ButtonStyle.Danger),
    btn('admin_back',             '⬅️ Retour',                ButtonStyle.Secondary),
  );
}
function stockAdminButtons() {
  return new ActionRowBuilder().addComponents(
    btn('admin_supprimer_avis', '🗑️ Supprimer un avis', ButtonStyle.Danger),
    btn('admin_back',           '⬅️ Retour Panel',       ButtonStyle.Secondary),
  );
}
function verifyButton() {
  return row(btn('btn_get_verified', '✅ Je veux être vérifié', ButtonStyle.Success));
}

function buildAddAvisModal() {
  return new ModalBuilder().setCustomId('modal_addavis').setTitle('Ajouter un avis au stock')
    .addComponents(
      new ActionRowBuilder().addComponents(
        new TextInputBuilder().setCustomId('input_texte').setLabel("Texte de l'avis").setStyle(TextInputStyle.Paragraph).setRequired(true).setPlaceholder('Écris ici le texte que le user devra poster...')
      ),
      new ActionRowBuilder().addComponents(
        new TextInputBuilder().setCustomId('input_lien').setLabel('Lien associé').setStyle(TextInputStyle.Short).setRequired(true).setPlaceholder('https://...')
      ),
    );
}
function ajouterEncoreButton() {
  return row(btn('admin_addavis_encore', '➕ Ajouter un autre avis', ButtonStyle.Primary));
}

// ════════════════════════════════════════════════════════════
//  SLASH COMMANDS
// ════════════════════════════════════════════════════════════
const commands = [
  new SlashCommandBuilder().setName('avis').setDescription('Ouvrir ton dashboard avis'),
  new SlashCommandBuilder().setName('panel').setDescription('Panel administrateur (admin only)'),
  new SlashCommandBuilder().setName('verify').setDescription('Demander la vérification'),
  new SlashCommandBuilder().setName('setupverify').setDescription('Poster le message de vérification ici (admin)'),
  new SlashCommandBuilder().setName('addavis').setDescription('Ajouter des avis au stock (admin)'),
  new SlashCommandBuilder().setName('importpdf').setDescription('Enregistrer un PDF (1 avis/3j automatique) (admin)')
    .addAttachmentOption(opt =>
      opt.setName('fichier').setDescription('Le fichier PDF à importer').setRequired(true)
    ),
  new SlashCommandBuilder().setName('pushpdf').setDescription('Forcer un push immédiat des PDFs vers le stock (admin)'),
  new SlashCommandBuilder().setName('pdfstatus').setDescription('Voir l\'état des PDFs enregistrés (admin)'),
];

// ════════════════════════════════════════════════════════════
//  CLIENT
// ════════════════════════════════════════════════════════════
const client = new Client({
  intents: [
    GatewayIntentBits.Guilds,
    GatewayIntentBits.GuildMessages,
    GatewayIntentBits.MessageContent,
    GatewayIntentBits.GuildMembers,
  ],
});

// ─── READY ──────────────────────────────────────────────────
client.once('ready', async () => {
  console.log(`✅ Connecté : ${client.user.tag}`);
  client.user.setActivity('Gestion des avis 💰', { type: 3 });
  const rest = new REST({ version: '10' }).setToken(TOKEN);
  try {
    await rest.put(Routes.applicationGuildCommands(client.user.id, GUILD_ID), {
      body: commands.map(c => c.toJSON()),
    });
    console.log('✅ Slash commands enregistrées.');
  } catch (e) {
    console.error('❌ Erreur commands:', e);
  }

  // ── Planificateur : push automatique toutes les 3 jours ──
  const TROIS_JOURS_MS = 3 * 24 * 60 * 60 * 1000;

  function lancerPushAuto() {
    const pushed = pushDailyAvis();
    if (pushed > 0) {
      // Notifier les admins dans le premier channel accessible
      const guild = client.guilds.cache.get(GUILD_ID);
      if (guild) {
        const ch = guild.channels.cache.find(c => c.type === 0 && c.permissionsFor(guild.members.me)?.has('SendMessages'));
        if (ch) {
          ch.send({
            embeds: [new EmbedBuilder().setColor(C.success)
              .setTitle('🔄 Push automatique — 3 jours')
              .setDescription(`**${pushed}** nouvel(s) avis ajouté(s) au stock depuis les PDFs.`)
              .setFooter({ text: 'Prochain push dans 3 jours' })
              .setTimestamp()],
          }).catch(() => {});
        }
      }
    }
    // Re-planifier
    setTimeout(lancerPushAuto, TROIS_JOURS_MS);
  }

  // Démarrer le planificateur après 3 jours (premier push manuel avec /pushpdf si besoin)
  setTimeout(lancerPushAuto, TROIS_JOURS_MS);
  console.log('⏰ Planificateur PDF (3 jours) démarré.');
});

// ─── MESSAGE (détection preuves — lien Google Maps) ─────────
client.on('messageCreate', async (message) => {
  if (message.author.bot) return;

  // Détecter un lien Google Maps dans le message
  const lienMatch = message.content.match(/https?:\/\/(?:maps\.app\.goo\.gl|www\.google\.[a-z.]+\/maps|maps\.google\.[a-z.]+)[^\s]*/i);
  if (!lienMatch) return;
  const lienAvis = lienMatch[0];

  const userData = getUser(message.author.id);
  const avisEnCours = userData.avis.find(a => a.status === 'en cours');
  if (!avisEnCours) return;

  const guild = client.guilds.cache.get(GUILD_ID);
  if (!guild) return;
  const member = await guild.members.fetch(message.author.id).catch(() => null);
  if (!member?.roles.cache.has(VERIFIED_ROLE_ID)) return;

  // Sauvegarder le lien de l'avis dans les données user pour la validation
  const users = getUsers();
  const uData = users.find(u => u.id === message.author.id);
  if (uData) {
    const a = uData.avis.find(a => a.id === avisEnCours.id);
    if (a) { a.lienAvis = lienAvis; saveUsers(users); }
  }

  const proofChannel = guild.channels.cache.get(PROOF_CHANNEL_ID);
  if (!proofChannel) { console.error('❌ PROOF_CHANNEL_ID introuvable !'); return; }

  const adminMentions = ADMIN_IDS.map(id => `<@${id}>`).join(' ');
  await proofChannel.send({
    content: `🔔 ${adminMentions} — Nouvelle preuve à valider !`,
    embeds: [preuveEmbed(message.author, avisEnCours, lienAvis)],
    components: [validationButtons(message.author.id, avisEnCours.id)],
  });
  await message.reply('✅ Ton lien a bien été reçu ! Un admin va vérifier ton avis.').catch(() => {});
});

// ─── INTERACTIONS ────────────────────────────────────────────
client.on('interactionCreate', async (interaction) => {

  // ══ MODAL SUBMIT ════════════════════════════════════════════
  if (interaction.isModalSubmit()) {

    // Modifier solde
    if (interaction.customId === 'modal_input_solde') {
      if (!ADMIN_IDS.includes(interaction.user.id)) return interaction.reply({ content: '❌', ephemeral: true });
      const targetId = interaction.fields.getTextInputValue('input_user_id').trim();
      const valeur   = interaction.fields.getTextInputValue('input_montant').trim();
      const montant  = Math.round(parseFloat(valeur) * 100);
      if (isNaN(montant)) return interaction.reply({ embeds: [err('Montant invalide.')], ephemeral: true });
      const success = setBalance(targetId, montant);
      if (!success) return interaction.reply({ embeds: [err("Utilisateur introuvable. Vérifie l'ID.")], ephemeral: true });
      return interaction.reply({ embeds: [ok(`Solde de <@${targetId}> mis à jour : **${(montant/100).toFixed(2)} €**`)], ephemeral: true });
    }

    // Annuler avis en cours
    if (interaction.customId === 'modal_input_annul') {
      if (!ADMIN_IDS.includes(interaction.user.id)) return interaction.reply({ content: '❌', ephemeral: true });
      const targetId = interaction.fields.getTextInputValue('input_user_id').trim();
      const success = annulerAvisEnCours(targetId);
      if (!success) return interaction.reply({ embeds: [err("Aucun avis en cours pour cet utilisateur.")], ephemeral: true });
      return interaction.reply({ embeds: [ok(`Avis en cours de <@${targetId}> annulé. L'avis est remis dans le stock.`)], ephemeral: true });
    }

    // Supprimer un avis du stock
    if (interaction.customId === 'modal_supprimer_avis') {
      if (!ADMIN_IDS.includes(interaction.user.id)) return interaction.reply({ content: '❌', ephemeral: true });
      const rawId  = interaction.fields.getTextInputValue('input_avis_id').trim();
      const avisId = parseInt(rawId);
      if (isNaN(avisId)) return interaction.reply({ embeds: [err('ID invalide. Entre un nombre.')], ephemeral: true });
      const success = deleteAvis(avisId);
      if (!success) return interaction.reply({ embeds: [err(`Aucun avis **#${avisId}** trouvé dans le stock.`)], ephemeral: true });
      return interaction.reply({ embeds: [ok(`Avis **#${avisId}** supprimé définitivement du stock.`)], ephemeral: true });
    }

    // Ajouter un avis via modal (chaîne)
    if (interaction.customId === 'modal_addavis') {
      if (!ADMIN_IDS.includes(interaction.user.id)) return interaction.reply({ content: '❌', ephemeral: true });
      const texte = interaction.fields.getTextInputValue('input_texte').trim();
      const lien  = interaction.fields.getTextInputValue('input_lien').trim();
      const id    = addAvis({ texte, lien });
      const total = getStock().length;
      return interaction.reply({
        embeds: [
          new EmbedBuilder().setColor(C.success)
            .setTitle('✅ Avis ajouté !')
            .addFields(
              { name: '🆔 ID',    value: `**#${id}**`,    inline: true },
              { name: '📦 Stock', value: `**${total} avis** au total`, inline: true },
              { name: '📝 Texte', value: texte.slice(0, 200) },
              { name: '🔗 Lien',  value: lien },
            )
            .setFooter({ text: 'Clique sur le bouton pour en ajouter un autre' }),
        ],
        components: [ajouterEncoreButton()],
        ephemeral: true,
      });
    }

    return;
  }

  // ══ SLASH COMMANDS ══════════════════════════════════════════
  if (interaction.isChatInputCommand()) {
    const { commandName, user, member } = interaction;

    // /verify — donne le rôle automatiquement via bouton
    if (commandName === 'verify') {
      if (member.roles.cache.has(VERIFIED_ROLE_ID))
        return interaction.reply({ content: '✅ Tu es déjà vérifié !', ephemeral: true });
      return interaction.reply({
        embeds: [new EmbedBuilder().setColor(C.info).setTitle('🔐 Vérification').setDescription('Clique sur le bouton pour obtenir le rôle vérifié et accéder aux avis.')],
        components: [verifyButton()],
        ephemeral: true,
      });
    }

    // /setupverify — poster le message dans le salon (admin)
    if (commandName === 'setupverify') {
      if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
      await interaction.channel.send({
        embeds: [
          new EmbedBuilder().setColor(C.info)
            .setTitle('🔐 Vérification requise')
            .setDescription("Clique sur le bouton ci-dessous pour être vérifié et accéder au système d'avis rémunérés.")
            .setFooter({ text: 'Avis Cash Bot • Vérification' }),
        ],
        components: [verifyButton()],
      });
      return interaction.reply({ content: '✅ Message de vérification posté.', ephemeral: true });
    }

    // /avis
    if (commandName === 'avis') {
      if (!member.roles.cache.has(VERIFIED_ROLE_ID))
        return interaction.reply({ content: '❌ Tu dois être **vérifié**. Utilise `/verify`.', ephemeral: true });
      const u = getUser(user.id);
      return interaction.reply({ embeds: [dashboardEmbed(u, user)], components: [dashboardButtons()], ephemeral: true });
    }

    // /panel
    if (commandName === 'panel') {
      if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
      return interaction.reply({ embeds: [adminPanelEmbed()], components: [adminPanelButtons()], ephemeral: true });
    }

    // /addavis → ouvre le modal de saisie
    if (commandName === 'addavis') {
      if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
      return interaction.showModal(buildAddAvisModal());
    }

    // /importpdf → importer un PDF dans le pdfStore (1 avis poussé tous les 3 jours)
    if (commandName === 'importpdf') {
      if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });

      const attachment = interaction.options.getAttachment('fichier');
      if (!attachment.name.endsWith('.pdf')) {
        return interaction.reply({ content: '❌ Le fichier doit être un `.pdf`.', ephemeral: true });
      }

      await interaction.reply({ content: '⏳ Téléchargement et analyse du PDF en cours...', ephemeral: true });

      try {
        const response = await fetch(attachment.url);
        const arrayBuffer = await response.arrayBuffer();
        const buffer = Buffer.from(arrayBuffer);

        const nomFichier = attachment.name.replace('.pdf', '');
        const { parsed, stored } = await importPdfToStore(buffer, nomFichier);

        if (!stored || parsed === 0) {
          return interaction.editReply({ content: `⚠️ Aucun avis détecté dans ce PDF. Vérifie le format.` });
        }

        const store = getPdfStore();
        const totalPdfs = store.length;
        return interaction.editReply({
          content: [
            `✅ **PDF enregistré : \`${nomFichier}\`**`,
            `📄 **${parsed}** avis détectés`,
            `📦 **${totalPdfs}** PDF(s) en stock au total`,
            ``,
            `⏰ **Le premier avis sera ajouté au stock lors du prochain push automatique (toutes les 3 jours).**`,
            `💡 Tu peux forcer un push immédiat avec \`/pushpdf\`.`,
          ].join('\n'),
        });
      } catch (e) {
        console.error('❌ Erreur import PDF:', e);
        return interaction.editReply({ content: `❌ Erreur lors de l'import : ${e.message}` });
      }
    }

    // /pushpdf → forcer un push immédiat (admin)
    if (commandName === 'pushpdf') {
      if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
      const pushed = pushDailyAvis();
      const store = getPdfStore();
      const restants = store.reduce((acc, e) => acc + Math.max(0, e.avis.length - e.curseur), 0);
      return interaction.reply({
        embeds: [ok(`Push manuel effectué !\n➕ **${pushed}** avis ajouté(s) au stock.\n📋 **${restants}** avis restant(s) dans les PDFs.`)],
        ephemeral: true,
      });
    }

    // /pdfstatus → voir l'état des PDFs en stock (admin)
    if (commandName === 'pdfstatus') {
      if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
      const store = getPdfStore();
      if (store.length === 0)
        return interaction.reply({ embeds: [err('Aucun PDF en stock.')], ephemeral: true });

      const lines = store.map(e => {
        const reste = e.avis.length - e.curseur;
        const lastPush = e.lastPush || 'jamais';
        return `📄 **${e.entreprise}** — ${e.curseur}/${e.avis.length} poussés | ${reste} restant(s) | dernier push : \`${lastPush}\``;
      });

      return interaction.reply({
        embeds: [new EmbedBuilder().setColor(C.info)
          .setTitle('📂 État des PDFs')
          .setDescription(lines.join('\n'))
          .setFooter({ text: `${store.length} PDF(s) enregistré(s)` })
          .setTimestamp()],
        ephemeral: true,
      });
    }

    return;
  }

  // ══ BUTTONS ══════════════════════════════════════════════════
  if (!interaction.isButton()) return;
  const { customId, user, member } = interaction;

  // ── Vérification automatique (donner le rôle)
  if (customId === 'btn_get_verified') {
    const guild = client.guilds.cache.get(GUILD_ID);
    const targetMember = await guild.members.fetch(user.id).catch(() => null);
    if (!targetMember) return interaction.reply({ content: '❌ Erreur.', ephemeral: true });
    if (targetMember.roles.cache.has(VERIFIED_ROLE_ID))
      return interaction.reply({ content: '✅ Tu es déjà vérifié !', ephemeral: true });
    await targetMember.roles.add(VERIFIED_ROLE_ID).catch(e => console.error('Erreur ajout rôle:', e));
    return interaction.reply({ embeds: [ok('Tu es maintenant **vérifié** ! Utilise `/avis` pour commencer.')], ephemeral: true });
  }

  // ── Retour dashboard
  if (customId === 'btn_back_dashboard') {
    const u = getUser(user.id);
    return interaction.update({ embeds: [dashboardEmbed(u, user)], components: [dashboardButtons()] });
  }

  // ── Prendre un avis
  if (customId === 'btn_prendre_avis') {
    if (!member.roles.cache.has(VERIFIED_ROLE_ID))
      return interaction.reply({ content: '❌ Non vérifié.', ephemeral: true });
    const u = getUser(user.id);
    const enCours = u.avis.find(a => a.status === 'en cours');

    if (!enCours && aDejaFaitAvisAujourdhui(user.id)) {
      return interaction.update({
        embeds: [new EmbedBuilder().setColor(C.danger).setTitle('⏰ Limite journalière atteinte')
          .setDescription("Tu as déjà pris un avis aujourd'hui. Reviens **demain** !")
          .setFooter({ text: 'Limite : 1 avis par jour' })],
        components: [backDash()],
      });
    }

    if (enCours) {
      return interaction.update({
        embeds: [new EmbedBuilder().setColor(C.warning).setTitle('⚠️ Avis déjà en cours')
          .setDescription("Tu as déjà un avis en cours ! Envoie ta preuve avant d'en prendre un nouveau.")
          .addFields(
            { name: '📝 Ton avis', value: '```' + enCours.texte + '```' },
            { name: '🔗 Lien',     value: enCours.lien },
          )
          .setFooter({ text: `Avis #${enCours.id}` })],
        components: [backDash()],
      });
    }

    const available = getAvailableAvis();
    if (available.length === 0) {
      return interaction.update({
        embeds: [err('Aucun avis disponible pour le moment. Reviens plus tard !')],
        components: [backDash()],
      });
    }

    const avis = available[0];
    assignAvisToUser(user.id, avis);
    return interaction.update({ embeds: [avisAssignéEmbed(avis)], components: [backDash()] });
  }

  // ── Mes avis
  if (customId === 'btn_mes_avis') {
    const u = getUser(user.id);
    return interaction.update({ embeds: [mesAvisEmbed(u, user)], components: [backDash()] });
  }

  // ── Retirer (dashboard)
  if (customId === 'btn_retirer') {
    const u = getUser(user.id);
    if (u.balance <= 0)
      return interaction.update({ embeds: [err("Tu n'as aucune balance à retirer.")], components: [backDash()] });
    return interaction.update({ embeds: [retraitEmbed(u, user)], components: [retraitButtons(user.id)] });
  }

  // ── Retrait confirmer → ping admin dans le ticket
  if (customId.startsWith('retrait_confirm_')) {
    const targetId = customId.replace('retrait_confirm_', '');
    if (user.id !== targetId) return interaction.reply({ content: '❌ Action non autorisée.', ephemeral: true });

    const u   = getUser(user.id);
    const bal = (u.balance / 100).toFixed(2);
    const guild = client.guilds.cache.get(GUILD_ID);
    const adminMentions = ADMIN_IDS.map(id => `<@${id}>`).join(' ');

    // Chercher le ticket et envoyer la demande dedans
    const ticket = guild ? findTicket(guild, user.id) : null;
    if (ticket) {
      await ticket.send({
        content: adminMentions,
        embeds: [retraitTicketEmbed(user, bal)],
        components: [payerButton(user.id)],
      }).catch(() => {});
    } else {
      // Fallback DM admin
      if (guild) {
        for (const adminId of ADMIN_IDS) {
          const admin = await guild.members.fetch(adminId).catch(() => null);
          if (admin) admin.send(`💸 **Retrait** de <@${user.id}> (${user.username}) : **${bal} €**`).catch(() => {});
        }
      }
    }

    return interaction.update({
      embeds: [ok(`Demande de retrait de **${bal} €** envoyée dans ton ticket ! Un admin va confirmer.`)],
      components: [backDash()],
    });
  }

  // ── Admin : paiement effectué → reset balance + renommer ticket
  if (customId.startsWith('payer_')) {
    if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
    const targetId = customId.replace('payer_', '');
    const u   = getUser(targetId);
    const bal = (u.balance / 100).toFixed(2);

    resetBalance(targetId);

    const guild = client.guilds.cache.get(GUILD_ID);
    if (guild) {
      const targetMember = await guild.members.fetch(targetId).catch(() => null);
      if (targetMember) {
        const ticket = findTicket(guild, targetId);
        if (ticket) {
          const cleanPseudo = targetMember.user.username.toLowerCase().replace(/[^a-z0-9]/g, '');
          await ticket.setName(`${cleanPseudo}-paye`).catch(() => {});
          await ticket.send({
            content: `<@${targetId}>`,
            embeds: [new EmbedBuilder().setColor(C.success)
              .setTitle('✅ Paiement confirmé !')
              .setDescription(`Ton retrait de **${bal} €** a été effectué. Ton solde est remis à zéro.`)
              .setFooter({ text: 'Merci et à bientôt !' })],
          }).catch(() => {});
        }
      }
    }

    return interaction.update({
      embeds: [ok(`Paiement de **${bal} €** confirmé pour <@${targetId}>. Solde remis à zéro.`)],
      components: [],
    });
  }

  // ── Admin : retour panel
  if (customId === 'admin_back') {
    if (!ADMIN_IDS.includes(user.id)) return;
    return interaction.update({ embeds: [adminPanelEmbed()], components: [adminPanelButtons()] });
  }

  // ── Admin : supprimer un avis du stock → ouvrir modal
  if (customId === 'admin_supprimer_avis') {
    if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
    const modal = new ModalBuilder().setCustomId('modal_supprimer_avis').setTitle('Supprimer un avis du stock')
      .addComponents(
        new ActionRowBuilder().addComponents(
          new TextInputBuilder().setCustomId('input_avis_id').setLabel("ID de l'avis à supprimer").setStyle(TextInputStyle.Short).setRequired(true).setPlaceholder('Ex: 5')
        ),
      );
    return interaction.showModal(modal);
  }

  // ── Admin : ajouter un autre avis (bouton après ajout)
  if (customId === 'admin_addavis_encore') {
    if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
    return interaction.showModal(buildAddAvisModal());
  }

  // ── Admin : stock
  if (customId === 'admin_stock') {
    if (!ADMIN_IDS.includes(user.id)) return;
    return interaction.update({ embeds: [stockEmbed(getStock())], components: [stockAdminButtons()] });
  }

  // ── Admin : users
  if (customId === 'admin_users') {
    if (!ADMIN_IDS.includes(user.id)) return;
    return interaction.update({ embeds: [usersEmbed(getUsers())], components: [backAdmin()] });
  }

  // ── Admin : avis en cours
  if (customId === 'admin_en_cours') {
    if (!ADMIN_IDS.includes(user.id)) return;
    return interaction.update({ embeds: [avisEnCoursEmbed(getUsers())], components: [backAdmin()] });
  }

  // ── Admin : menu modifier
  if (customId === 'admin_modifier') {
    if (!ADMIN_IDS.includes(user.id)) return;
    return interaction.update({
      embeds: [new EmbedBuilder().setColor(C.danger).setTitle('✏️ Modifier un utilisateur')
        .setDescription("Choisis une action. Tu devras entrer l'**ID Discord** de l'utilisateur.")],
      components: [modifierAdminButtons()],
    });
  }

  // ── Admin : modifier solde → ouvrir modal
  if (customId === 'admin_modif_solde') {
    if (!ADMIN_IDS.includes(user.id)) return;
    const modal = new ModalBuilder().setCustomId('modal_input_solde').setTitle('Modifier le solde')
      .addComponents(
        new ActionRowBuilder().addComponents(
          new TextInputBuilder().setCustomId('input_user_id').setLabel("ID Discord de l'utilisateur").setStyle(TextInputStyle.Short).setRequired(true)
        ),
        new ActionRowBuilder().addComponents(
          new TextInputBuilder().setCustomId('input_montant').setLabel('Nouveau solde en € (ex: 1.50)').setStyle(TextInputStyle.Short).setRequired(true)
        ),
      );
    return interaction.showModal(modal);
  }

  // ── Admin : annuler avis en cours → ouvrir modal
  if (customId === 'admin_modif_avis_annul') {
    if (!ADMIN_IDS.includes(user.id)) return;
    const modal = new ModalBuilder().setCustomId('modal_input_annul').setTitle('Annuler avis en cours')
      .addComponents(
        new ActionRowBuilder().addComponents(
          new TextInputBuilder().setCustomId('input_user_id').setLabel("ID Discord de l'utilisateur").setStyle(TextInputStyle.Short).setRequired(true)
        ),
      );
    return interaction.showModal(modal);
  }

  // ── Admin : approve preuve
  if (customId.startsWith('approve_')) {
    if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
    const [, targetUserId, rawId] = customId.split('_');
    const avisId = parseInt(rawId);
    if (!validateAvis(targetUserId, avisId, 'validé'))
      return interaction.update({ embeds: [err('Avis introuvable.')], components: [] });

    // ── Google Sheets : compteur + lien avis dans l'onglet entreprise ──
    const allUsers = getUsers();
    const targetUserData = allUsers.find(u => u.id === targetUserId);
    if (targetUserData) {
      const avisData = targetUserData.avis.find(a => a.id === avisId);
      if (avisData?.lien) {
        // Retrouver le nom de l'entreprise depuis le pdfStore
        const pdfStore = getPdfStore();
        const pdfEntry = pdfStore.find(e => e.avis.some(a => a.lien === avisData.lien));
        const nomEntreprise = pdfEntry ? pdfEntry.entreprise : null;
        await incrementSheetCounter(avisData.lien, avisData.lienAvis || null, nomEntreprise);
      }
    }
    // ────────────────────────────────────────────────────────

    const reward = (REWARD_AMOUNT / 100).toFixed(2);
    const guild  = client.guilds.cache.get(GUILD_ID);

    if (guild) {
      const targetMember = await guild.members.fetch(targetUserId).catch(() => null);
      if (targetMember) {
        const ticket = findTicket(guild, targetUserId);
        if (ticket) {
          const updatedUser = getUser(targetUserId);
          const totalBal = (updatedUser.balance / 100).toFixed(2);
          const cleanPseudo = targetMember.user.username.toLowerCase().replace(/[^a-z0-9]/g, '');

          // Renommer avec le total cumulé
          await ticket.setName(`${cleanPseudo}-${totalBal}eur-non-paye`).catch(() => {});

          // Message dans le ticket
          await ticket.send({
            content: `<@${targetUserId}>`,
            embeds: [new EmbedBuilder().setColor(C.success)
              .setTitle('✅ Avis validé !')
              .setDescription(`**+${reward} €** ont été ajoutés à ton solde !`)
              .addFields(
                { name: '💰 Gain',       value: `**+${reward} €**`,  inline: true },
                { name: '💳 Solde total', value: `**${totalBal} €**`, inline: true },
                { name: '💸 Statut',      value: '❌ Non payé',       inline: true },
              )
              .setFooter({ text: 'Utilise /avis → Retirer pour demander ton paiement' })],
          }).catch(() => {});
        }
      }
    }

    return interaction.update({
      embeds: [ok(`Avis **#${avisId}** validé ! **+${reward} €** ajoutés à <@${targetUserId}>.`)],
      components: [],
    });
  }

  // ── Admin : reject preuve
  if (customId.startsWith('reject_')) {
    if (!ADMIN_IDS.includes(user.id)) return interaction.reply({ content: '❌ Accès refusé.', ephemeral: true });
    const [, targetUserId, rawId] = customId.split('_');
    const avisId = parseInt(rawId);
    if (!validateAvis(targetUserId, avisId, 'refusé'))
      return interaction.update({ embeds: [err('Avis introuvable.')], components: [] });

    // Message dans le ticket
    const guild = client.guilds.cache.get(GUILD_ID);
    if (guild) {
      const ticket = findTicket(guild, targetUserId);
      if (ticket) {
        await ticket.send({
          content: `<@${targetUserId}>`,
          embeds: [new EmbedBuilder().setColor(C.danger)
            .setTitle('❌ Avis refusé')
            .setDescription(`Ton avis **#${avisId}** a été refusé. Tu peux en reprendre un nouveau demain.`)
            .setFooter({ text: 'Utilise /avis pour reprendre' })],
        }).catch(() => {});
      }
    }

    return interaction.update({
      embeds: [err(`Avis **#${avisId}** refusé. L'avis est remis dans le stock.`)],
      components: [],
    });
  }
});

// ════════════════════════════════════════════════════════════
//  LOGIN
// ════════════════════════════════════════════════════════════
client.login(TOKEN);
