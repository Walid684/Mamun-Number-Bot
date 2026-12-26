require('dotenv').config();
const TelegramBot = require('node-telegram-bot-api');
const mongoose = require('mongoose');
const axios = require('axios');
const express = require('express');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const XLSX = require('xlsx');

// ==========================================
// 0. MASTER SITES JSON DATA
// ==========================================
const MASTER_SITES = [
  { "name": "instagram", "icon": "5319160079465857105" },
  { "name": "facebook", "icon": "5323261730283863478" },
  { "name": "whatsapp", "icon": "5334998226636390258" },
  { "name": "discord", "icon": "5325612636467903082" },
  { "name": "snapchat", "icon": "5330248916224983855" },
  { "name": "telegram", "icon": "5330237710655306682" },
  { "name": "threads", "icon": "5334592721594105691" },
  { "name": "tiktok", "icon": "5327982530702359565" },
  { "name": "wechat", "icon": "5332524123610430820" },
  { "name": "twiter", "icon": "5330337435500951363" },
  { "name": "amazon", "icon": "5346056560537779652" },
  { "name": "apple", "icon": "5334955749409834455" },
  { "name": "netflix", "icon": "5318911503938634641" },
  { "name": "linkedin", "icon": "5346024520081751155" }
];

// ==========================================
// 1. CUSTOM EMOJI CONFIGURATION
// ==========================================
const CUSTOM_EMOJIS = {
    BOTTOM_BAR: { GET_NUMBER: "6276302328882533160", MY_STATS: "6276085720796893665", LIVE_TRAFFIC: "6206343625232619150", SUPPORT: "5296445960237367552", ADMIN_PANEL: "6129805886383723340" },
    INLINE_ACTIONS: { COPY: "5190447043545438788", AGAIN: "5841282292814715608", GROUP: "5424818078833715060", CHANGE: "6206188632747808299", BACK: "6084482488078437565", DELETE: "5929362112026517915", ADD: "5397916757333654639", WITHDRAW: "6336565697912510423", NUMBER: "6215463953925934839", SMS: "6084551628461967966" },
    PAYMENTS: { BKASH: "6084377871265041519", NAGAD: "6082388335039351641", ROCKET: "6084843995475742197", BINANCE: "5454205576512818013" },
    UI_ELEMENTS: { SUCCESS: "6084551628461967966", ERROR: "6267039884016358504", TIMEOUT: "6267262260243076354", ON: "6269194596094317437", OFF: "6269223265001017592", WD_SUCCESS: "6205984471477393007", WD_WAITING: "5843838485550602426", WD_REJECT: "6276115154207774402", GLOBE: "6188045471118790922", PIN: "6159063903683744747", WAITING: "5337172996211648018", LOADING: "6276302328882533160", MONEY: "6190336264940559752", USER: "5843672377690431039", PARTY: "5388632425314140043", FIRE: "6269288252151173172", GEAR: "5341715473882955310", MEMO: "5282843764451195532", HEART: "6217569656132079210", RECYCLE: "6282730730988508620", GRP_DIVIDER: "5909203549878753352", DEFAULT_FLAG: "6114021507908767611", DEFAULT_SITE: "5922317339163893182" },
    WELCOME_MSG: { CROWN: "5843963310185132171", CASTLE: "5353027129250453493", BOSS: "5908839598645058370", LAUGH: "5269531045165816230" },
    BROADCAST_MSG: { BELL: "6257780484281997093", MEGAPHONE: "6215041273309434461" }
};

// ==========================================
// 2FA (TOTP) GENERATOR (NO EXTERNAL PACKAGE)
// ==========================================
function generateTOTP(secret) {
    const base32chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
    const cleanSecret = String(secret).toUpperCase().replace(/[^A-Z2-7]/g, '');
    if (!cleanSecret || cleanSecret.length < 8) return null;
    let bits = '';
    for (let i = 0; i < cleanSecret.length; i++) {
        const val = base32chars.indexOf(cleanSecret.charAt(i));
        if (val === -1) return null;
        bits += val.toString(2).padStart(5, '0');
    }
    const bytes = [];
    for (let i = 0; i + 8 <= bits.length; i += 8) bytes.push(parseInt(bits.substring(i, i + 8), 2));
    const key = Buffer.from(bytes);
    const epoch = Math.floor(Date.now() / 1000);
    const timeStep = 30;
    const counter = Math.floor(epoch / timeStep);
    const remaining = timeStep - (epoch % timeStep);

    const counterBuf = Buffer.alloc(8);
    counterBuf.writeUInt32BE(Math.floor(counter / 0x100000000), 0);
    counterBuf.writeUInt32BE(counter >>> 0, 4);

    const hmac = crypto.createHmac('sha1', key).update(counterBuf).digest();
    const offset = hmac[hmac.length - 1] & 0x0f;
    const code = (((hmac[offset] & 0x7f) << 24) | ((hmac[offset + 1] & 0xff) << 16) | ((hmac[offset + 2] & 0xff) << 8) | (hmac[offset + 3] & 0xff)) % 1000000;
    return { code: String(code).padStart(6, '0'), remaining };
}

// ==========================================
// COUNTRY CODE MAPPING
// ==========================================
const COUNTRY_CODES = { "1": "US", "7": "RU", "20": "EG", "27": "ZA", "31": "NL", "32": "BE", "33": "FR", "34": "ES", "39": "IT", "40": "RO", "44": "GB", "49": "DE", "60": "MY", "61": "AU", "62": "ID", "63": "PH", "64": "NZ", "65": "SG", "66": "TH", "81": "JP", "82": "KR", "84": "VN", "86": "CN", "90": "TR", "91": "IN", "92": "PK", "93": "AF", "94": "LK", "95": "MM", "98": "IR", "212": "MA", "213": "DZ", "216": "TN", "218": "LY", "220": "GM", "221": "SN", "222": "MR", "223": "ML", "224": "GN", "225": "CI", "226": "BF", "227": "NE", "228": "TG", "229": "BJ", "230": "MU", "231": "LR", "232": "SL", "233": "GH", "234": "NG", "235": "TD", "236": "CF", "237": "CM", "242": "CG", "243": "CD", "244": "AO", "250": "RW", "251": "ET", "252": "SO", "253": "DJ", "254": "KE", "255": "TZ", "256": "UG", "257": "BI", "258": "MZ", "260": "ZM", "261": "MG", "262": "RE", "263": "ZW", "264": "NA", "265": "MW", "266": "LS", "267": "BW", "268": "SZ", "351": "PT", "353": "IE", "358": "FI", "380": "UA", "382": "ME", "420": "CZ", "421": "SK", "441": "BM", "501": "BZ", "502": "GT", "503": "SV", "504": "HN", "505": "NI", "506": "CR", "507": "PA", "509": "HT", "591": "BO", "593": "EC", "595": "PY", "598": "UY", "880": "BD", "966": "SA", "971": "AE", "972": "IL", "977": "NP", "992": "TJ", "993": "TM", "994": "AZ", "995": "GE", "996": "KG", "998": "UZ" };
function getCountryShortName(numberStr) { let num = String(numberStr).replace(/\D/g, ''); for (let i = 4; i >= 1; i--) { let prefix = num.substring(0, i); if (COUNTRY_CODES[prefix]) return COUNTRY_CODES[prefix]; } return "UN"; }
function getStandardFlag(countryCode) { if (!countryCode || countryCode === 'UN' || countryCode === 'AUTO') return '🌍'; const code = countryCode.toUpperCase(); if (code.length !== 2 || !/^[A-Z]{2}$/.test(code)) return '🌍'; const offset = 127397; return String.fromCodePoint(code.charCodeAt(0) + offset, code.charCodeAt(1) + offset); }

const tge = (id, fallback = '✨') => { if (!id) return fallback; if (/^\d+$/.test(id)) return `<tg-emoji emoji-id="${id}">${fallback}</tg-emoji>`; return id; };
function getPayEmoji(methodName) { const name = methodName.toLowerCase(); if (name.includes('bkash') || name.includes('বিকাশ')) return CUSTOM_EMOJIS.PAYMENTS.BKASH; if (name.includes('nagad') || name.includes('নগদ')) return CUSTOM_EMOJIS.PAYMENTS.NAGAD; if (name.includes('rocket') || name.includes('রকেট')) return CUSTOM_EMOJIS.PAYMENTS.ROCKET; if (name.includes('binance') || name.includes('বাইনান্স')) return CUSTOM_EMOJIS.PAYMENTS.BINANCE; return CUSTOM_EMOJIS.INLINE_ACTIONS.WITHDRAW; }
function escapeHtml(text) { if (!text) return ''; return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }
function resolveMkBaseUrl(rawUrl) {
    const clean = String(rawUrl || 'https://v1mknetwork.com/api/v3/public').trim().replace(/\/+$/, '');
    return clean
        .replace(/mknetworkbd\.com/gi, 'v1mknetwork.com')
        .replace(/vlmknetwork\.com/gi, 'v1mknetwork.com');
}
function resolveSlBaseUrl(rawUrl) {
    const clean = String(rawUrl || 'http://slvirtualnumber.com/api/v1/developer').trim().replace(/\/+$/, '');
    if (/\/api\/v1\/developer$/i.test(clean)) return clean;
    if (/slvirtualnumber\.com$/i.test(clean)) return `${clean}/api/v1/developer`;
    return clean;
}
function extractRealOTP(smsText) {
    if (!smsText) return "CODE FOUND"; let text = String(smsText);
    const waMatch = text.match(/(?:whatsapp|wa\b|v\.whatsapp).*?(?:\b|code[:\s]*)(\d{3})[- ]?(\d{3})\b/i) || text.match(/\b(\d{3})-(\d{3})\b/); if (waMatch && !/^0+$/.test(waMatch[1] + waMatch[2])) return waMatch[1] + waMatch[2];
    const spacedMatch = text.match(/\b(\d{3})\s(\d{3})\b/); if (spacedMatch && !/^0+$/.test(spacedMatch[1] + spacedMatch[2])) return spacedMatch[1] + spacedMatch[2];
    const codePatterns = [ /\bcode\s*[:\s]*(\d{4,8})\b/i, /\bkode\s*[:\s]*(\d{4,8})\b/i, /\botp\s*[:\s]*(\d{4,8})\b/i, /\bverification\s*code\s*[:\s]*(\d{4,8})\b/i, ];
    for (let pattern of codePatterns) { let match = text.match(pattern); if (match) { let code = match[1]; if (!/^0+$/.test(code)) return code; } }
    const sixDigit = text.match(/\b\d{6}\b/g); if (sixDigit) { const valid = sixDigit.filter(m => !/^0+$/.test(m)); if (valid.length) return valid[0]; }
    const allMatches = text.match(/\b\d{4,8}\b/g); if (allMatches) { const validMatches = allMatches.filter(m => !/^0+$/.test(m)); if (validMatches.length > 0) return validMatches[0]; }
    return "CODE FOUND";
}

// iVASMS .xlsx Parser (Range | Number | A2P | P2P starting from row 4)
function parseIvasmsXlsx(buffer) {
    const wb = XLSX.read(buffer, { type: 'buffer' });
    const sheetName = wb.SheetNames[0];
    const sheet = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const numbers = [];
    let rangeLabel = '';

    for (let i = 0; i < rows.length; i++) {
        const row = rows[i] || [];
        const colA = String(row[0] ?? '').trim();
        const colB = String(row[1] ?? '').trim();
        if (colA.toLowerCase() === 'range' && colB.toLowerCase() === 'number') continue;
        if (colA.toLowerCase().includes('ivas sms')) continue;

        const digits = colB.replace(/\D/g, '');
        if (digits.length >= 7) {
            numbers.push(digits);
            if (!rangeLabel && colA) rangeLabel = colA;
        }
    }
    return { numbers, rangeLabel };
}

// ==========================================
// FILE HANDLERS (Flags & Sites) 
// ==========================================
const FLAGS_FILE = path.join(__dirname, 'flags.json');
const SITES_FILE = path.join(__dirname, 'sites.json');
let flagsCache = null; let sitesCache = null;

const SiteModel = mongoose.model('Site', new mongoose.Schema({ name: String, icon: String }));
const FlagModel = mongoose.model('Flag', new mongoose.Schema({ countryFullName: String, countryShortName: String, emojiId: String }));

function loadFlags() { if (flagsCache) return flagsCache; try { if (!fs.existsSync(FLAGS_FILE)) fs.writeFileSync(FLAGS_FILE, JSON.stringify([])); flagsCache = JSON.parse(fs.readFileSync(FLAGS_FILE, 'utf8')); } catch (e) { flagsCache = []; } return flagsCache; }
function saveFlags(flags) { flagsCache = flags; fs.writeFileSync(FLAGS_FILE, JSON.stringify(flags, null, 2)); FlagModel.deleteMany({}).then(() => FlagModel.insertMany(flags)).catch(()=>{}); }
function loadSites() { if (sitesCache) return sitesCache; try { if (!fs.existsSync(SITES_FILE)) fs.writeFileSync(SITES_FILE, JSON.stringify([])); sitesCache = JSON.parse(fs.readFileSync(SITES_FILE, 'utf8')); } catch (e) { sitesCache = []; } return sitesCache; }
function saveSites(sites) { sitesCache = sites; fs.writeFileSync(SITES_FILE, JSON.stringify(sites, null, 2)); SiteModel.deleteMany({}).then(() => SiteModel.insertMany(sites)).catch(()=>{}); }

// ==========================================
// DUMMY WEB SERVER & SETUP
// ==========================================
const app = express(); app.get('/', (req, res) => res.send('OTP EMPIRE Bot is Live!')); const port = process.env.PORT || 3000; app.listen(port, () => console.log(`🌐 Web server running on port ${port}`));
const bot = new TelegramBot(process.env.BOT_TOKEN, { polling: true });
const ADMIN_IDS = process.env.ADMIN_ID ? String(process.env.ADMIN_ID).split(',').map(id => parseInt(id.trim())).filter(id => !isNaN(id)) : [];
function isAdmin(chatId) { return ADMIN_IDS.includes(parseInt(chatId)); }
let botInfo = {}; bot.getMe().then(info => { botInfo = info; console.log(`🤖 Bot Username: @${botInfo.username}`); });

process.on('unhandledRejection', (err) => {
    const code = err?.code || err?.cause?.code || '';
    if (code === 'ECONNRESET' || code === 'ETIMEDOUT' || code === 'EAI_AGAIN') {
        console.warn(`⚠️ Network transient error (${code}) ignored.`);
        return;
    }
    console.error('❌ Unhandled Rejection:', err);
});

bot.on('polling_error', (err) => {
    const code = err?.code || '';
    if (code === 'EFATAL' || code === 'ECONNRESET' || code === 'ETIMEDOUT') {
        console.warn(`⚠️ Polling transient error: ${code}`);
        return;
    }
    console.error('❌ Polling Error:', err.message || err);
});

// ==========================================
// MONGODB SCHEMAS 
// ==========================================
mongoose.connect(process.env.MONGO_URI).then(async () => {
    console.log("✅ MongoDB Connected!");
    try { await mongoose.connection.collection('orders').dropIndex('createdAt_1'); } catch(e) { }
    const dbSites = await SiteModel.find({}, '-_id -__v').lean(); if (dbSites.length > 0) { sitesCache = dbSites; fs.writeFileSync(SITES_FILE, JSON.stringify(sitesCache, null, 2)); }
    const dbFlags = await FlagModel.find({}, '-_id -__v').lean(); if (dbFlags.length > 0) { flagsCache = dbFlags; fs.writeFileSync(FLAGS_FILE, JSON.stringify(flagsCache, null, 2)); }
}).catch(err => console.error("❌ DB Error:", err));

const UserSchema = new mongoose.Schema({ telegramId: String, username: String, balance: { type: Number, default: 0 }, isBanned: { type: Boolean, default: false }, joinedAt: { type: Date, default: Date.now } });
const User = mongoose.model('User', UserSchema);
const RangeSchema = new mongoose.Schema({ countryShortName: { type: String, lowercase: true }, siteName: { type: String, lowercase: true }, rid: String, panel: String, countryDisplayName: String });
const Range = mongoose.model('Range', RangeSchema);
const OrderSchema = new mongoose.Schema({ userId: String, number: String, status: { type: String, default: 'pending' }, createdAt: { type: Date, default: Date.now } });
const Order = mongoose.model('Order', OrderSchema);
const WithdrawSchema = new mongoose.Schema({ userId: String, method: String, account: String, amount: Number, status: { type: String, default: 'pending' }, date: { type: Date, default: Date.now } });
const Withdraw = mongoose.model('Withdraw', WithdrawSchema);
const BulkNumberSchema = new mongoose.Schema({ number: String, siteName: { type: String, lowercase: true }, countryShortName: { type: String, lowercase: true }, status: { type: String, default: 'available' }, addedAt: { type: Date, default: Date.now } });
const BulkNumber = mongoose.model('BulkNumber', BulkNumberSchema);

const DEFAULT_PANELS = [
    { name: 'Stexsms', apiUrl: 'https://api.2oo9.cloud/MXS47FLFX0U/tness/@public/api', apiKey: '', isActive: false },
    { name: 'Voltxsms', apiUrl: 'https://api.2oo9.cloud/MXS47FLFX0U/tnevs/@public/api', apiKey: '', isActive: false },
    { name: 'Zenexnetwork', apiUrl: 'https://api.zenexnetwork.com/v1', apiKey: '', isActive: false },
    { name: 'Mknetwork', apiUrl: 'https://v1mknetwork.com/api/v3/public', apiKey: '', isActive: false },
    { name: 'Lamix', apiUrl: 'https://panel.lamix.org/api/v1', apiKey: '', isActive: false },
    { name: 'FastXOtp', apiUrl: 'https://2eee7.com/@Access/@Bot/2eee7/@public/api', apiKey: '', isActive: false },
    { name: 'Xeron', apiUrl: 'http://xeron.network:8080', apiKey: '', isActive: false },
    { name: 'Slvirtualnumber', apiUrl: 'http://slvirtualnumber.com/api/v1/developer', apiKey: '', isActive: false },
    { name: 'Ivasms', apiUrl: 'https://www.ivasms.com/api/v1', apiKey: '', isActive: false }
];

const SettingsSchema = new mongoose.Schema({ 
    id: { type: String, default: 'main' }, otpRate: { type: Number, default: 1 }, minWithdraw: { type: Number, default: 50 }, withdrawMethods: { type: Array, default: ['Binance', 'bKash', 'Nagad'] }, 
    otpGroupId: String, liveTrafficLink: String, supportLink: String, groupChannelLink: String, forceChannels: { type: Array, default: [] }, multiNumberCount: { type: Number, default: 1 },
    panels: { type: Array, default: DEFAULT_PANELS }, globalOtpEnabled: { type: Boolean, default: false }
});
const Settings = mongoose.model('Settings', SettingsSchema);

async function initSettings() {
    let s = await Settings.findOne({ id: 'main' });
    if (!s) { await Settings.create({ id: 'main' }); } 
    else {
        let updated = false;
        if (s.panels && typeof s.panels[0] === 'string') {
            s.panels = DEFAULT_PANELS.map(p => p.name === 'Stexsms' ? { ...p, apiKey: process.env.PROVIDER_API_KEY || '', isActive: true } : p);
            s.globalOtpEnabled = false; updated = true;
        } else {
            const dgdIdx = s.panels.findIndex(p => String(p.name).toLowerCase() === 'dgdnetwork');
            const slExisting = s.panels.find(p => String(p.name).toLowerCase() === 'slvirtualnumber');
            if (dgdIdx > -1) {
                const oldDgd = s.panels[dgdIdx];
                if (!slExisting) {
                    s.panels[dgdIdx] = { name: 'Slvirtualnumber', apiUrl: 'http://slvirtualnumber.com/api/v1/developer', apiKey: oldDgd.apiKey || '', isActive: false };
                } else {
                    s.panels.splice(dgdIdx, 1);
                }
                updated = true;
            }
            for (let dp of DEFAULT_PANELS) {
                const existing = s.panels.find(p => p.name.toLowerCase() === dp.name.toLowerCase());
                if (!existing) {
                    s.panels.push(dp); updated = true;
                } else if (dp.name === 'Mknetwork') {
                    const fixedUrl = resolveMkBaseUrl(existing.apiUrl);
                    if (existing.apiUrl !== fixedUrl) { existing.apiUrl = fixedUrl; updated = true; }
                } else if (dp.name === 'Slvirtualnumber') {
                    const fixedUrl = resolveSlBaseUrl(existing.apiUrl);
                    if (existing.apiUrl !== fixedUrl) { existing.apiUrl = fixedUrl; updated = true; }
                }
            }
        }
        if (updated) await s.save();
    }
}
initSettings();

// ==========================================
// Helper Functions
// ==========================================
const getSiteCustomEmojiId = (siteData) => { if (!siteData || !siteData.icon) return CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_SITE; return /^\d+$/.test(siteData.icon) ? siteData.icon : CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_SITE; };
const getFlagCustomEmojiId = (flagData) => { if (!flagData || !flagData.emojiId) return CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_FLAG; return /^\d+$/.test(flagData.emojiId) ? flagData.emojiId : CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_FLAG; };
const getFlagEmojiHtml = (flagData, shortCode) => { let sc = shortCode || (flagData ? flagData.countryShortName : 'UN'); const fallbackFlag = getStandardFlag(sc); return `<tg-emoji emoji-id="${getFlagCustomEmojiId(flagData)}">${fallbackFlag}</tg-emoji>`; };
const buildGrid = (items, columns = 2) => { let grid = []; for (let i = 0; i < items.length; i += columns) grid.push(items.slice(i, i + columns)); return grid; };

async function detectSiteData(msgText, fallbackSid = '') { const activeSites = loadSites(); let text = String(msgText).toLowerCase(); for (let s of activeSites) if (text.includes(s.name.toLowerCase())) return s; for (let s of MASTER_SITES) if (text.includes(s.name.toLowerCase())) return s; let sidLower = String(fallbackSid).toLowerCase(); for (let s of activeSites) if (sidLower.includes(s.name.toLowerCase())) return s; for (let s of MASTER_SITES) if (sidLower.includes(s.name.toLowerCase())) return s; return null; }
async function detectSiteEmoji(msgText, fallbackSid = '') { const site = await detectSiteData(msgText, fallbackSid); return site ? site.icon : CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_SITE; }
async function isBannedUser(chatId) { if (isAdmin(chatId)) return false; const u = await User.findOne({ telegramId: String(chatId) }); return u ? u.isBanned : false; }
async function checkForceChannels(chatId) {
    if (isAdmin(chatId)) return true; const settings = await Settings.findOne({ id: 'main' }); if (!settings || !settings.forceChannels || settings.forceChannels.length === 0) return true;
    let notJoined = []; for (let channel of settings.forceChannels) { try { const member = await bot.getChatMember(channel, chatId); if (member.status === 'left' || member.status === 'kicked') notJoined.push(channel); } catch (err) { } }
    if (notJoined.length > 0) { let kb = notJoined.map((ch, i) => ([{ text: `📢 JOIN CHANNEL ${i + 1}`, url: `https://t.me/${ch.replace('@', '')}`, style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP }])); kb.push([{ text: '✅ JOINED', callback_data: 'check_joined', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.COPY }]); bot.sendMessage(chatId, `<b>⚠️ YOU MUST JOIN OUR CHANNELS TO USE THIS BOT!</b>`, { parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); return false; }
    return true;
}

function clearScheduledTimers(key) {
    const list = activeTimers.get(key);
    if (Array.isArray(list)) {
        list.forEach(t => clearTimeout(t));
    } else if (list) {
        clearInterval(list);
        clearTimeout(list);
    }
    activeTimers.delete(key);
}

const mkErrorLogged = new Set();
function logMkOnce(tag, err) {
    const status = err?.response?.status || err?.code || 'ERR';
    const key = `${tag}_${status}`;
    if (mkErrorLogged.has(key)) return;
    mkErrorLogged.add(key);
    console.warn(`⚠️ MKNETWORK ${tag} (${status}):`, JSON.stringify(err?.response?.data || err?.message || ''));
}

// ==========================================
// OTP POLLING CORE
// ==========================================
const activeTimers = new Map();
const messageNumbersTracker = new Map();
const ivasmsSessions = new Map();
const rentalMetaMap = new Map();

function updateMainMessage(chatId, messageId) {
    const tracker = messageNumbersTracker.get(messageId); if (!tracker) return;
    let allTimeout = true; let anyWaiting = false;
    const buttons = []; const siteEmojiId = tracker.siteData ? tracker.siteData.icon : CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_SITE;
    const isIvasmsTracker = String(tracker.rangeData?.panel || '').toLowerCase() === 'ivasms';

    for (let num in tracker.numStatus) {
        let status = tracker.numStatus[num]; if (status !== 'timeout') allTimeout = false; if (status === 'waiting') anyWaiting = true;
        let btnEmoji = siteEmojiId; if (status === 'success') btnEmoji = CUSTOM_EMOJIS.UI_ELEMENTS.SUCCESS; if (status === 'timeout') btnEmoji = CUSTOM_EMOJIS.UI_ELEMENTS.TIMEOUT;
        buttons.push([{ text: `📱 +${num}`, copy_text: { text: `+${num}` }, style: "primary", icon_custom_emoji_id: btnEmoji }]);
        if (isIvasmsTracker) {
            buttons.push([{ text: '📩 OTP CHECK', callback_data: `iv_chk_${messageId}_${num}`, style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.SMS }]);
        }
    }
    const nums = Object.keys(tracker.numStatus);
    if (nums.length === 1) { buttons.push([ { text: '🔄 CHANGE', callback_data: `change_num_${tracker.rangeData._id}_${nums[0]}`, style: "danger", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.CHANGE }, { text: '👥 GROUP', url: tracker.settingsLink || 'https://t.me/your_otp_group', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP } ]); } 
    else { buttons.push([ { text: '♻️ CHANGE ALL', callback_data: `change_all_${tracker.rangeData._id}`, style: "danger", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.CHANGE }, { text: '👥 GROUP', url: tracker.settingsLink || 'https://t.me/your_otp_group', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP } ]); }

    const finalFlagHtml = getFlagEmojiHtml(tracker.dynFlagDb, tracker.detectedShort); const siteEmojiHtml = `<tg-emoji emoji-id="${siteEmojiId}">🌐</tg-emoji>`;
    let headerStatus = `${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WAITING, '⌛')} WAITING FOR OTP...`;
    if (!anyWaiting && allTimeout) headerStatus = `${tge(CUSTOM_EMOJIS.UI_ELEMENTS.TIMEOUT, '⏰')} OTP TIMEOUT (15 MIN)`; else if (!anyWaiting) headerStatus = `${tge(CUSTOM_EMOJIS.UI_ELEMENTS.SUCCESS, '✅')} COMPLETED`; else if (Object.values(tracker.numStatus).includes('timeout')) headerStatus = `${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WAITING, '⌛')} WAITING FOR OTP...`;

    const header = `<b>${siteEmojiHtml} Country: ${finalFlagHtml} ${tracker.countryName} (${tracker.detectedShort.toUpperCase()}) ${tge(CUSTOM_EMOJIS.UI_ELEMENTS.HEART, '🫀')}\n${headerStatus}</b>`;
    bot.editMessageText(header, { chat_id: chatId, message_id: messageId, parse_mode: 'HTML', reply_markup: { inline_keyboard: buttons } }).catch(()=>{});
    if (!anyWaiting) messageNumbersTracker.delete(messageId);
}

async function sendOtpSuccess(chatId, cleanNumber, otpMsgText, rangeData, siteData, settings) {
    let detectedShort = getCountryShortName(cleanNumber);
    const dynFlagDb = loadFlags().find(f => f.countryShortName === detectedShort.toLowerCase());
    const extractCode = extractRealOTP(otpMsgText);
    const finalFlagHtml = getFlagEmojiHtml(dynFlagDb, detectedShort);

    const boxedFlagAndNumber = `<b>╔════════════════════╗\n   ${finalFlagHtml} +${cleanNumber}\n╚════════════════════╝</b>`;
    const addedAmountTxt = `<i>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.MONEY, '💰')} +${settings.otpRate} tk added</i>`;
    const fullSuccessText = `${boxedFlagAndNumber}\n${addedAmountTxt}`;

    bot.sendMessage(chatId, fullSuccessText, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [
        [{ text: `${extractCode}`, copy_text: { text: extractCode }, style: "success", icon_custom_emoji_id: await detectSiteEmoji(otpMsgText, siteData?.name || '') }],
        [ { text: '🔄 AGAIN', callback_data: `again_num_${rangeData._id}`, style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.AGAIN }, { text: '👥 GROUP', url: settings.liveTrafficLink || 'https://t.me/your_otp_group', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP } ]
    ]}}).catch(()=>{});

    if (settings.otpGroupId) {
        try {
            const siteForGroup = await detectSiteData(otpMsgText, siteData?.name || '');
            const siteIconHtmlAuto = `<tg-emoji emoji-id="${siteForGroup ? siteForGroup.icon : CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_SITE}">🌐</tg-emoji>`; 
            const maskedNumber = cleanNumber.length > 5 ? cleanNumber.slice(0, 3) + tge(CUSTOM_EMOJIS.UI_ELEMENTS.RECYCLE, '♻️') + cleanNumber.slice(-3) : cleanNumber.slice(0, 2) + tge(CUSTOM_EMOJIS.UI_ELEMENTS.RECYCLE, '♻️') + cleanNumber.slice(-2);
            const safeRangeId = String(rangeData.rid).replace(/[^a-zA-Z0-9_-]/g, ''); const safeSid = siteForGroup ? siteForGroup.name : String(siteData?.name || 'AUTO').replace(/[^a-zA-Z0-9]/g, ''); const safePanel = String(rangeData.panel).replace(/[^a-zA-Z0-9_-]/g, '');
            const grpTxt = `<b>${finalFlagHtml} #${detectedShort} ${siteIconHtmlAuto} +${maskedNumber}</b>\n<blockquote>${escapeHtml(otpMsgText)}</blockquote>`;
            bot.sendMessage(settings.otpGroupId, grpTxt, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [
                [{ text: extractCode.toUpperCase(), copy_text: { text: extractCode }, style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.COPY }],
                [ { text: '📱 GET NUMBER', url: `https://t.me/${botInfo.username}?start=getnum_${safeRangeId}_${safeSid}_${safePanel}`, style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.GET_NUMBER }, { text: '👥 CHANNEL', url: settings.groupChannelLink || 'https://t.me/your_channel', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP } ]
            ]}}).catch(()=>{});
        } catch (gErr) {}
    }
}

async function checkOTP_Lamix(chatId, messageId, cleanNumber, rangeData, siteData, panelConf) {
    let attempts = 0; const maxAttempts = 300; const settings = await Settings.findOne({ id: 'main' });
    const seenMessageIds = new Set(); let gotAtLeastOne = false;
    const timer = setInterval(async () => {
        attempts++;
        if (attempts >= maxAttempts) {
            clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber);
            await BulkNumber.deleteOne({ number: cleanNumber });
            await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: gotAtLeastOne ? 'completed' : 'timeout' } });
            if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = gotAtLeastOne ? 'success' : 'timeout'; updateMainMessage(chatId, messageId); }
            return;
        }
        try {
            const res = await axios.get(`${panelConf.apiUrl}/messages?number=${cleanNumber}&limit=5`, { headers: { 'Authorization': `Bearer ${panelConf.apiKey}` }, timeout: 3000 });
            if (res.data?.records && res.data.records.length > 0) {
                for (let record of res.data.records) {
                    if (!seenMessageIds.has(record.time)) {
                        seenMessageIds.add(record.time); gotAtLeastOne = true;
                        if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = 'success'; updateMainMessage(chatId, messageId); }
                        await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: 'completed' } });
                        let userRecord = await User.findOne({ telegramId: String(chatId) }); if(userRecord) { userRecord.balance = parseFloat((userRecord.balance + (settings.otpRate || 1)).toFixed(2)); await userRecord.save(); }
                        await sendOtpSuccess(chatId, cleanNumber, record.content, rangeData, siteData, settings);
                    }
                }
            }
        } catch (err) {}
    }, 3000); activeTimers.set(cleanNumber, timer);
}

async function fetchIvasmsMessagesOnce(cleanNumber, panelConf) {
    const res = await axios.get(`${panelConf.apiUrl}/messages`, {
        params: { number: cleanNumber, per_page: 20 },
        headers: { 'Authorization': `Bearer ${panelConf.apiKey}`, 'Accept': 'application/json' },
        timeout: 6000
    });
    const msgs = res.data?.data || [];
    return (res.data?.success && Array.isArray(msgs)) ? msgs : [];
}

async function processIvasmsMessages(chatId, messageId, cleanNumber, rangeData, siteData, settings, msgs, seenSigs) {
    let foundNew = false;
    for (let m of msgs) {
        const sig = `${m.received_at || ''}_${m.source || ''}_${m.message || ''}`;
        if (!seenSigs.has(sig) && m.message) {
            seenSigs.add(sig); foundNew = true;
            if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = 'success'; updateMainMessage(chatId, messageId); }
            await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: 'completed' } });
            let userRecord = await User.findOne({ telegramId: String(chatId) }); if(userRecord) { userRecord.balance = parseFloat((userRecord.balance + (settings.otpRate || 1)).toFixed(2)); await userRecord.save(); }
            await sendOtpSuccess(chatId, cleanNumber, String(m.message), rangeData, siteData || (m.source ? { name: String(m.source).toLowerCase() } : null), settings);
        }
    }
    return foundNew;
}

async function checkOTP_Ivasms(chatId, messageId, cleanNumber, rangeData, siteData, panelConf) {
    const sessionKey = `${messageId}_${cleanNumber}`;
    const session = { chatId, messageId, cleanNumber, rangeData, siteData, panelConf, seenSigs: new Set(), gotAtLeastOne: false, backoffUntil: 0, cancelled: false };
    ivasmsSessions.set(sessionKey, session);
    clearScheduledTimers(cleanNumber);

    const offsetsSec = [];
    for (let cycle = 0; cycle < 15; cycle++) {
        const base = cycle * 60;
        offsetsSec.push(base + 20, base + 30, base + 40, base + 50, base + 60);
    }

    const handles = offsetsSec.map((sec, idx) => setTimeout(async () => {
        if (session.cancelled) return;
        const isLast = idx === offsetsSec.length - 1;
        if (Date.now() >= session.backoffUntil) {
            try {
                const settings = await Settings.findOne({ id: 'main' });
                const msgs = await fetchIvasmsMessagesOnce(cleanNumber, panelConf);
                if (msgs.length > 0) {
                    const gotNew = await processIvasmsMessages(chatId, messageId, cleanNumber, rangeData, siteData, settings, msgs, session.seenSigs);
                    if (gotNew) session.gotAtLeastOne = true;
                }
            } catch (err) {
                if (err.response?.status === 429) {
                    const retrySec = parseInt(err.response?.headers?.['retry-after'] || err.response?.data?.retry_after || 15, 10);
                    session.backoffUntil = Date.now() + (isNaN(retrySec) ? 15 : Math.min(retrySec, 60)) * 1000;
                    console.log(`⚠️ iVASMS Rate Limit (429) - backing off ${retrySec || 15}s`);
                }
            }
        }
        if (isLast && !session.cancelled) {
            clearScheduledTimers(cleanNumber);
            ivasmsSessions.delete(sessionKey);
            await BulkNumber.deleteOne({ number: cleanNumber });
            await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: session.gotAtLeastOne ? 'completed' : 'timeout' } });
            if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = session.gotAtLeastOne ? 'success' : 'timeout'; updateMainMessage(chatId, messageId); }
        }
    }, sec * 1000));

    activeTimers.set(cleanNumber, handles);
}

async function checkOTP_Mknetwork(chatId, messageId, cleanNumber, rangeData, siteData, requestId, panelConf) {
    let attempts = 0; const maxAttempts = 900; const settings = await Settings.findOne({ id: 'main' });
    const seenSmsIds = new Set(); let gotAtLeastOne = false;
    const baseUrl = resolveMkBaseUrl(panelConf.apiUrl);
    const timer = setInterval(async () => {
        attempts++;
        if (attempts >= maxAttempts) { clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber); await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: gotAtLeastOne ? 'completed' : 'timeout' } }); if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = gotAtLeastOne ? 'success' : 'timeout'; updateMainMessage(chatId, messageId); } return; }
        try {
            const res = await axios.post(`${baseUrl}/check/status`, { request_ids: [parseInt(requestId)] }, { headers: { 'mknetwork-key': panelConf.apiKey, 'Content-Type': 'application/json' }, timeout: 4000 });
            const results = res.data?.data?.results || [];
            const resultObj = results.find(r => r.request_id == requestId);
            if (!resultObj) return;

            if (resultObj.status === 'expired' || resultObj.status === 'not_found') {
                clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber);
                await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: gotAtLeastOne ? 'completed' : 'timeout' } });
                if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = gotAtLeastOne ? 'success' : 'timeout'; updateMainMessage(chatId, messageId); }
                return;
            }

            if (resultObj.status === 'success' || resultObj.status === 'multiple') {
                const msgList = Array.isArray(resultObj.messages) && resultObj.messages.length > 0
                    ? resultObj.messages
                    : [{ sms_id: `${requestId}_${resultObj.otp_code || ''}_${resultObj.full_sms || ''}`, full_sms: resultObj.full_sms || resultObj.otp_code }];

                let deliveredNew = false;
                for (let m of msgList) {
                    const smsId = String(m.sms_id || `${m.seq || ''}_${m.received_at || ''}_${m.full_sms || m.otp_code || ''}`);
                    const smsText = String(m.full_sms || m.otp_code || '');
                    if (smsText && !seenSmsIds.has(smsId)) {
                        seenSmsIds.add(smsId); deliveredNew = true; gotAtLeastOne = true;
                        let userRecord = await User.findOne({ telegramId: String(chatId) }); if(userRecord) { userRecord.balance = parseFloat((userRecord.balance + (settings.otpRate || 1)).toFixed(2)); await userRecord.save(); }
                        await sendOtpSuccess(chatId, cleanNumber, smsText, rangeData, siteData, settings);
                    }
                }
                if (deliveredNew) {
                    if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = 'success'; updateMainMessage(chatId, messageId); }
                    await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: 'completed' } });
                }
            }
        } catch (err) { logMkOnce('CHECK', err); }
    }, 3500); activeTimers.set(cleanNumber, timer);
}

async function checkOTP_Slvirtualnumber(chatId, messageId, cleanNumber, rangeData, siteData, rentalId, panelConf) {
    let attempts = 0; const maxAttempts = 450; let gotAtLeastOne = false;
    const seenMsgIds = new Set();
    const settings = await Settings.findOne({ id: 'main' });
    const slBase = resolveSlBaseUrl(panelConf.apiUrl);
    const timer = setInterval(async () => {
        attempts++;
        if (attempts >= maxAttempts) {
            clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber); rentalMetaMap.delete(cleanNumber);
            await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: gotAtLeastOne ? 'completed' : 'timeout' } });
            if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = gotAtLeastOne ? 'success' : 'timeout'; updateMainMessage(chatId, messageId); }
            return;
        }
        try {
            const res = await axios.get(`${slBase}/check-otp/${encodeURIComponent(rentalId)}`, {
                headers: { 'X-API-KEY': panelConf.apiKey, 'Accept': 'application/json' },
                timeout: 5000
            });
            const d = res.data?.data;
            if (res.data?.status === 'success' && d) {
                const status = String(d.status || '').toUpperCase();
                if (status === 'RECEIVED' || d.otpCode || d.fullSms || (Array.isArray(d.messages) && d.messages.length > 0)) {
                    const msgList = Array.isArray(d.messages) && d.messages.length > 0
                        ? d.messages
                        : [{ id: d.receivedAt || d.otpCode || d.fullSms, fullSms: d.fullSms || d.otpCode, senderCli: d.service || '' }];
                    let deliveredNew = false;
                    for (let m of msgList) {
                        const sig = String(m.id || `${m.receivedAt || ''}_${m.fullSms || m.otpCode || ''}`);
                        const smsText = String(m.fullSms || m.otpCode || d.fullSms || d.otpCode || '');
                        if (smsText && !seenMsgIds.has(sig)) {
                            seenMsgIds.add(sig); deliveredNew = true; gotAtLeastOne = true;
                            let userRecord = await User.findOne({ telegramId: String(chatId) }); if (userRecord) { userRecord.balance = parseFloat((userRecord.balance + (settings.otpRate || 1)).toFixed(2)); await userRecord.save(); }
                            await sendOtpSuccess(chatId, cleanNumber, smsText, rangeData, siteData || (m.senderCli ? { name: String(m.senderCli).toLowerCase() } : null), settings);
                        }
                    }
                    if (deliveredNew) {
                        if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = 'success'; updateMainMessage(chatId, messageId); }
                        await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: 'completed' } });
                    }
                } else if (status === 'EXPIRED' || status === 'CANCELLED') {
                    clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber); rentalMetaMap.delete(cleanNumber);
                    await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: gotAtLeastOne ? 'completed' : 'timeout' } });
                    if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = gotAtLeastOne ? 'success' : 'timeout'; updateMainMessage(chatId, messageId); }
                }
            }
        } catch (err) {}
    }, 2500); activeTimers.set(cleanNumber, timer);
}

async function checkOTP(chatId, messageId, cleanNumber, rangeData, siteData) {
    let attempts = 0; const maxAttempts = 900; const targetDigitOnly = String(cleanNumber).replace(/\D/g, ''); const settings = await Settings.findOne({ id: 'main' });
    const panelConf = settings.panels.find(p => p.name === rangeData.panel); if (!panelConf || !panelConf.apiUrl || !panelConf.apiKey) return;
    
    let apiHeaders = {}; let otpUrl = '';
    const pLow = panelConf.name.toLowerCase();
    
    if (pLow === 'zenexnetwork') { apiHeaders = { 'mapikey': panelConf.apiKey }; otpUrl = `${panelConf.apiUrl}/numsuccess/info`; } 
    else if (pLow === 'fastxotp') { apiHeaders = { 'X-API-Key': panelConf.apiKey }; otpUrl = `${panelConf.apiUrl}/success-otp-info`; }
    else if (pLow === 'xeron') { apiHeaders = {}; otpUrl = `${panelConf.apiUrl}/${panelConf.apiKey}/@public/api/success-otp`; }
    else { apiHeaders = { 'mauthapi': panelConf.apiKey }; otpUrl = `${panelConf.apiUrl}/success-otp`; }

    const timer = setInterval(async () => {
        attempts++;
        if (attempts >= maxAttempts) { clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber); await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: 'timeout' } }); if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = 'timeout'; updateMainMessage(chatId, messageId); } return; }
        try {
            const res = await axios.get(otpUrl, { headers: apiHeaders, timeout: 3000 });
            const otps = res.data?.data?.otps || []; const otpDataRaw = otps.find(o => String(o.number).replace(/\D/g, '') === targetDigitOnly);
            if (otpDataRaw) {
                let otpMsg = otpDataRaw.message || otpDataRaw.otp || otpDataRaw.sms;
                clearInterval(activeTimers.get(cleanNumber)); activeTimers.delete(cleanNumber);
                if (messageId && messageNumbersTracker.has(messageId)) { let tracker = messageNumbersTracker.get(messageId); tracker.numStatus[cleanNumber] = 'success'; updateMainMessage(chatId, messageId); }
                await Order.updateMany({ number: String(cleanNumber), userId: { $in: [chatId, String(chatId), Number(chatId)] }, status: 'pending' }, { $set: { status: 'completed' } });
                let userRecord = await User.findOne({ telegramId: String(chatId) }); if(userRecord) { userRecord.balance = parseFloat((userRecord.balance + (settings.otpRate || 1)).toFixed(2)); await userRecord.save(); }
                await sendOtpSuccess(chatId, cleanNumber, otpMsg, rangeData, siteData, settings);
            }
        } catch (err) {}
    }, 1000); activeTimers.set(cleanNumber, timer);
}

// ==========================================
// LIVE CONSOLE POLLING (GLOBAL OTP)
// ==========================================
const consoleCache = new Set(); let isFirstConsolePoll = true; 
setInterval(async () => {
    try {
        const settings = await Settings.findOne({ id: 'main' }); if (!settings || !settings.otpGroupId || !settings.globalOtpEnabled) return;
        const activePanels = settings.panels.filter(p => p.isActive && p.apiKey && !['lamix', 'ivasms'].includes(p.name.toLowerCase()));
        
        for (let panel of activePanels) {
            try {
                let apiHeaders = {}; let consoleUrl = '';
                const pLow = panel.name.toLowerCase();
                const isFastX = pLow === 'fastxotp';
                const isMknetwork = pLow === 'mknetwork';
                const isZenex = pLow === 'zenexnetwork';
                const isXeron = pLow === 'xeron';
                const isSl = pLow === 'slvirtualnumber';

                if (isFastX) { apiHeaders = { 'X-API-Key': panel.apiKey }; consoleUrl = `${panel.apiUrl}/live-console?since=0&limit=55`; } 
                else if (isMknetwork) { const mkBase = resolveMkBaseUrl(panel.apiUrl); apiHeaders = { 'mknetwork-key': panel.apiKey }; consoleUrl = `${mkBase}/radar?limit=25`; } 
                else if (isSl) { const slBase = resolveSlBaseUrl(panel.apiUrl); apiHeaders = { 'X-API-KEY': panel.apiKey, 'Accept': 'application/json' }; consoleUrl = `${slBase}/live-console?limit=50`; }
                else if (isZenex) { apiHeaders = { 'mapikey': panel.apiKey }; consoleUrl = `${panel.apiUrl}/console`; }
                else if (isXeron) { apiHeaders = {}; consoleUrl = `${panel.apiUrl}/${panel.apiKey}/@public/api/console`; }
                else { apiHeaders = { 'mauthapi': panel.apiKey }; consoleUrl = `${panel.apiUrl}/console`; }
                
                const res = await axios.get(consoleUrl, { headers: apiHeaders, timeout: 5000 });
                let hits = [];
                
                if (isMknetwork) {
                    if (res.data?.meta?.code === 200 && res.data?.data?.feed) {
                        hits = res.data.data.feed.map(f => {
                            let rangePrefix = String(f.number).split('*')[0].replace(/\D/g, '');
                            return { time: f.time || Date.now(), range: rangePrefix, sid: 'AUTO', message: f.otp, sms: f.otp };
                        });
                    }
                } else if (isSl) {
                    if (res.data?.status === 'success' && Array.isArray(res.data?.data)) {
                        hits = res.data.data.map(x => {
                            const cleanNum = String(x.maskedNumber || x.rangePrefix || '').replace(/\D/g, '');
                            return {
                                time: x.receivedAt || x.id || Date.now(),
                                range: String(x.rangePrefix || cleanNum),
                                number: cleanNum,
                                sid: x.service || 'AUTO',
                                message: x.rawSnippet || x.otpCode || '',
                                sms: x.rawSnippet || x.otpCode || '',
                                hidden: true
                            };
                        });
                    }
                } else if (isFastX) {
                    if (res.data?.meta?.code === 200 && res.data?.data?.otps) {
                        hits = res.data.data.otps.map(o => {
                            let rangePrefix = String(o.range).replace(/X/g, '');
                            return { time: o.time || Date.now(), range: rangePrefix, sid: o.platform || 'AUTO', message: o.message || o.otp, sms: o.message || o.otp };
                        });
                    }
                } else if (isXeron) {
                    const rawList = Array.isArray(res.data?.data) ? res.data.data : (res.data?.data?.hits || res.data?.data?.otps || []);
                    hits = rawList.map(x => {
                        let cleanNum = String(x.number || x.range || '').replace(/\D/g, '');
                        let rangePrefix = x.range ? String(x.range) : (cleanNum.length >= 5 ? cleanNum.slice(0, 5) + 'XXX' : cleanNum);
                        return { time: x.time || Date.now(), range: rangePrefix, number: cleanNum, sid: x.platform || x.sid || 'AUTO', message: x.message || x.otp || '', sms: x.message || x.otp || '' };
                    });
                } else {
                    if (res.data?.meta?.code === 200 && res.data?.data?.hits) { hits = res.data.data.hits; }
                }

                if (hits && hits.length > 0) {
                    hits.sort((a, b) => a.time - b.time);
                    for (let hit of hits) {
                        const hitSignature = `${hit.range}_${hit.sid || hit.platform || 'AUTO'}_${hit.time}_${hit.message || hit.sms || ''}_${panel.name}`;
                        if (!consoleCache.has(hitSignature)) {
                            consoleCache.add(hitSignature); if (consoleCache.size > 1000) { const firstItem = consoleCache.values().next().value; consoleCache.delete(firstItem); }
                            
                            if (!isFirstConsolePoll) {
                                let rawMsg = String(hit.message || hit.sms || '');
                                let isMkHidden = (isMknetwork && rawMsg.includes('*')) || Boolean(hit.hidden);
                                
                                const siteData = await detectSiteData(rawMsg, hit.sid || hit.platform || 'AUTO'); 
                                const autoSiteEmojiId = siteData ? siteData.icon : CUSTOM_EMOJIS.UI_ELEMENTS.DEFAULT_SITE; 
                                const siteIconHtmlAuto = `<tg-emoji emoji-id="${autoSiteEmojiId}">🌐</tg-emoji>`; 
                                
                                const extractCode = isMkHidden ? 'HIDDEN' : extractRealOTP(rawMsg); 
                                const displayNum = String(hit.number || hit.range).replace(/\D/g, '');
                                const maskedGroupRange = displayNum.length > 5 ? displayNum.slice(0, 3) + tge(CUSTOM_EMOJIS.UI_ELEMENTS.RECYCLE, '♻️') + displayNum.slice(-3) : displayNum.slice(0, 2) + tge(CUSTOM_EMOJIS.UI_ELEMENTS.RECYCLE, '♻️') + displayNum.slice(-2);
                                let detectedShort = getCountryShortName(displayNum); 
                                const dynFlagDb = loadFlags().find(f => f.countryShortName === detectedShort.toLowerCase()); 
                                const finalFlagHtml = getFlagEmojiHtml(dynFlagDb, detectedShort); 
                                const safeRangeId = String(hit.range || displayNum).replace(/[^a-zA-Z0-9_-]/g, ''); 
                                const safeSid = siteData ? siteData.name : String(hit.sid || hit.platform || 'AUTO').replace(/[^a-zA-Z0-9]/g, ''); 
                                const safePanel = String(panel.name).replace(/[^a-zA-Z0-9_-]/g, '');
                                
                                let displayMsg = isMkHidden ? '🔒 OTP Hidden by Provider for Privacy' : rawMsg;
                                const grpTxt = `<b>${finalFlagHtml} #${detectedShort} ${siteIconHtmlAuto} +${maskedGroupRange}</b>\n<blockquote>${escapeHtml(displayMsg)}</blockquote>`;
                                
                                bot.sendMessage(settings.otpGroupId, grpTxt, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [
                                    [{ text: String(extractCode).toUpperCase(), copy_text: { text: isMkHidden ? '' : extractCode }, style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.COPY }],
                                    [ { text: '📱 GET NUMBER', url: `https://t.me/${botInfo.username}?start=getnum_${safeRangeId}_${safeSid}_${safePanel}`, style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.GET_NUMBER }, { text: '👥 CHANNEL', url: settings.groupChannelLink || 'https://t.me/your_channel', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP } ]
                                ]}}).catch(()=>{});
                            }
                        }
                    }
                }
            } catch (err) { if (panel.name.toLowerCase() === 'mknetwork') logMkOnce('RADAR', err); }
        }
        isFirstConsolePoll = false;
    } catch (err) {}
}, 2000); 

// ==========================================
// BOT UI & MESSAGE HANDLERS
// ==========================================
const adminState = {};
const userState = {};
let broadcastData = {};

bot.onText(/\/start(.*)/, async (msg, match) => {
    const chatId = msg.chat.id;
    if (await isBannedUser(chatId)) return bot.sendMessage(chatId, "<b>❌ YOU ARE BANNED FROM USING THIS BOT.</b>", {parse_mode: 'HTML'});
    await User.findOneAndUpdate({ telegramId: String(chatId) }, { telegramId: String(chatId), username: msg.from.username }, { upsert: true });
    if (!(await checkForceChannels(chatId))) return;

    const payload = match[1].trim();
    if (payload.startsWith('getnum_')) {
        const parts = payload.split('_'); const rid = parts[1]; const rawSid = parts[2] || 'AUTO'; const rawPanel = parts.slice(3).join('_') || 'Stexsms';
        let range = await Range.findOne({ rid });
        if (!range) range = { _id: `temp-${rid}-${rawSid}-${rawPanel}`, rid, countryShortName: 'AUTO', siteName: rawSid, panel: rawPanel };
        return triggerGetNumber(chatId, range);
    }

    let bottomKeyboard = { 
        keyboard: [
            [{ text: '📱 GET NUMBER', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.GET_NUMBER }],
            [ { text: '📊 BALANCE', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.MY_STATS }, { text: '📡 LIVE TRAFFIC', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.LIVE_TRAFFIC } ],
            [ { text: '🔐 2FA', style: 'primary' }, { text: '🎧 SUPPORT', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.SUPPORT } ]
        ], resize_keyboard: true 
    };
    if (isAdmin(chatId)) bottomKeyboard.keyboard.push([{ text: '⚙️ ADMIN PANEL', style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.ADMIN_PANEL }]);
    const welcomeMsg = `<b>${tge(CUSTOM_EMOJIS.WELCOME_MSG.CROWN, '👑')} স্বাগতম BOSS! ${tge(CUSTOM_EMOJIS.WELCOME_MSG.CASTLE, '🏰')}\n\n${tge(CUSTOM_EMOJIS.WELCOME_MSG.BOSS, '😎')} প্রিয় গ্রাহক, বিশ্বের যেকোনো প্রান্তের নাম্বার থেকে দ্রুতগামী OTP সেবা নিতে আপনি সঠিক জায়গায় এসেছেন।\n\n${tge(CUSTOM_EMOJIS.WELCOME_MSG.LAUGH, '🔥')} আমাদের কাছে রয়েছে সেরা রেটের সব নাম্বার! এখনই আপনার প্রয়োজনীয় সেবা বেছে নিন।\n\n${tge(CUSTOM_EMOJIS.UI_ELEMENTS.PIN, '👇')} নিচে থেকে অপশন সিলেক্ট করুন:</b>`;
    bot.sendMessage(chatId, welcomeMsg, { parse_mode: 'HTML', reply_markup: bottomKeyboard });
});

bot.on('message', async (msg) => {
    const chatId = msg.chat.id;
    const text = msg.text || ''; 
    if (await isBannedUser(chatId)) return;
    if (!msg.text && !msg.photo && !msg.video && !msg.document) return; 

    const settings = await Settings.findOne({ id: 'main' });

    // ----------- Bulk Upload (.txt for Lamix, .xlsx for Ivasms) ------------
    if (msg.document && adminState[chatId] && adminState[chatId].startsWith('WAITING_BLK_TXT_')) {
        const st = adminState[chatId];
        const parts = st.replace('WAITING_BLK_TXT_', '').split('_');
        const panelName = parts[0]; const site = parts[1]; const short = parts[2]; const name = parts.slice(3).join('_');
        const fileName = String(msg.document.file_name || '').toLowerCase();
        const isIvasmsBulk = panelName.toLowerCase() === 'ivasms';

        if (isIvasmsBulk) {
            if (!fileName.endsWith('.xlsx')) return bot.sendMessage(chatId, "<b>❌ IVASMS এর জন্য .XLSX ফাইল আপলোড করুন।</b>", {parse_mode: 'HTML'});
        } else {
            if (!fileName.endsWith('.txt')) return bot.sendMessage(chatId, "<b>❌ PLEASE UPLOAD A .TXT FILE.</b>", {parse_mode: 'HTML'});
        }

        bot.sendMessage(chatId, "<b>⏳ PROCESSING FILE...</b>", {parse_mode: 'HTML'});
        adminState[chatId] = null;

        try {
            const fileLink = await bot.getFileLink(msg.document.file_id);
            let numbers = [];
            let detectedRange = '';

            if (isIvasmsBulk) {
                const response = await axios.get(fileLink, { responseType: 'arraybuffer' });
                const parsed = parseIvasmsXlsx(Buffer.from(response.data));
                numbers = parsed.numbers;
                detectedRange = parsed.rangeLabel;
            } else {
                const response = await axios.get(fileLink);
                numbers = String(response.data).split(/\r?\n/).map(n => n.replace(/\D/g, '')).filter(n => n.length > 5);
            }

            if (numbers.length === 0) return bot.sendMessage(chatId, "<b>❌ NO VALID NUMBERS FOUND.</b>", {parse_mode: 'HTML'});

            let bulkDocs = numbers.map(n => ({ number: n, siteName: site, countryShortName: short, status: 'available' }));
            await BulkNumber.insertMany(bulkDocs);
            const rid = `${panelName.toLowerCase()}_bulk_${site}_${short}`;
            await Range.findOneAndUpdate({ rid }, { countryShortName: short, siteName: site, panel: panelName, countryDisplayName: name }, { upsert: true });
            const rangeInfo = detectedRange ? `\nRANGE: ${escapeHtml(detectedRange)}` : '';
            bot.sendMessage(chatId, `<b>✅ SUCCESSFULLY ADDED ${numbers.length} BULK NUMBERS FOR ${panelName.toUpperCase()} (SITE: ${site.toUpperCase()}, COUNTRY: ${name})${rangeInfo}!</b>`, {parse_mode: 'HTML'});
        } catch (err) { bot.sendMessage(chatId, `<b>❌ UPLOAD FAILED:\n${escapeHtml(err.message)}</b>`, {parse_mode: 'HTML'}); }
        return;
    }

    // ----------- Bottom Menu Buttons -----------
    if (text === '🔐 2FA' || text === '2FA') {
        userState[chatId] = 'WAITING_2FA_KEY';
        bot.sendMessage(chatId, `<b>🔐 আপনার 2FA Secret Key পাঠান:</b>`, { parse_mode: 'HTML' });
        return;
    }
    if (text === 'LIVE TRAFFIC' || text === '📡 LIVE TRAFFIC') {
        userState[chatId] = null;
        if (!settings.liveTrafficLink) return bot.sendMessage(chatId, "<b>⚠️ LIVE TRAFFIC CHANNEL LINK NOT SET BY ADMIN.</b>", {parse_mode: 'HTML'});
        bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WAITING, '📡')} JOIN OUR LIVE TRAFFIC CHANNEL:</b>`, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '📡 LIVE TRAFFIC', url: settings.liveTrafficLink, style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.LIVE_TRAFFIC }]] } });
        return;
    }
    if (text === 'SUPPORT' || text === '🎧 SUPPORT') {
        userState[chatId] = null;
        if (!settings.supportLink) return bot.sendMessage(chatId, "<b>⚠️ SUPPORT CONTACT NOT SET.</b>", {parse_mode: 'HTML'});
        bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.MEMO, '🎧')} CONTACT OUR SUPPORT TEAM:</b>`, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '🎧 CONTACT SUPPORT', url: settings.supportLink, style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.SUPPORT }]] } });
        return;
    }
    if (text === 'BALANCE' || text === '📊 BALANCE') {
        userState[chatId] = null;
        const today = new Date(); today.setHours(0,0,0,0);
        const queryUserId = { $in: [chatId, String(chatId), Number(chatId)] };
        const totalOtps = await Order.countDocuments({ userId: queryUserId, status: 'completed' });
        const todayOtps = await Order.countDocuments({ userId: queryUserId, status: 'completed', createdAt: { $gte: today } });
        const user = await User.findOne({ telegramId: String(chatId) });

        const statMsg = `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.USER, '📊')} YOUR ACCOUNT STATISTICS\n\n👤 USER ID: <code>${chatId}</code>\n${tge(CUSTOM_EMOJIS.UI_ELEMENTS.SUCCESS, '✅')} TOTAL OTPS: ${totalOtps}\n${tge(CUSTOM_EMOJIS.UI_ELEMENTS.FIRE, '🔥')} TODAY OTPS: ${todayOtps}\n${tge(CUSTOM_EMOJIS.UI_ELEMENTS.MONEY, '💰')} TOTAL BALANCE: ${user.balance.toFixed(2)} TK</b>\n`;
        bot.sendMessage(chatId, statMsg, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '💸 WITHDRAW FUNDS', callback_data: 'user_withdraw', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.WITHDRAW }]] } });
        return;
    }
    if (text === 'ADMIN PANEL' || text === '⚙️ ADMIN PANEL') {
        userState[chatId] = null;
        if (!isAdmin(chatId)) return;
        bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.GEAR, '⚙️')} ADMIN CONTROL PANEL</b>`, {
            parse_mode: 'HTML',
            reply_markup: {
                inline_keyboard: [
                    [{ text: '📈 AD STATS', callback_data: 'admin_stats', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.MY_STATS }, { text: '👥 USER MANAGE', callback_data: 'admin_user_manage', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.USER }],
                    [{ text: '🎛️ MANAGE PANELS', callback_data: 'admin_manage_panels', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.GEAR }, { text: '🌐 MANAGE SITES', callback_data: 'admin_manage_sites', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.GEAR }],
                    [{ text: '⚙️ MANAGE RANGES', callback_data: 'admin_manage_ranges', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.MY_STATS }],
                    [{ text: '📢 CL / GRP', callback_data: 'admin_cfg_channels', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP }, { text: '💳 PAY MANAGE', callback_data: 'admin_cfg_pay', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.WITHDRAW }],
                    [{ text: '📢 BROADCAST', callback_data: 'admin_broadcast_init', style: "danger", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP }]
                ]
            }
        });
        return;
    }
    if (text === 'GET NUMBER' || text === '📱 GET NUMBER') { userState[chatId] = null; return sendSiteSelection(chatId); }

    // ----------- User States -----------
    if (userState[chatId] === 'WAITING_2FA_KEY') {
        userState[chatId] = null;
        const totp = generateTOTP(text.trim());
        if (!totp) return bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.ERROR, '❌')} INVALID 2FA KEY! অনুগ্রহ করে সঠিক Base32 2FA Key দিন।</b>`, { parse_mode: 'HTML' });
        bot.sendMessage(chatId, `<b>🔐 2FA OTP GENERATED!\n⏳ Valid for: ${totp.remaining}s\n\n👇 কপি করতে নিচের কোডে ক্লিক করুন:</b>`, {
            parse_mode: 'HTML',
            reply_markup: { inline_keyboard: [[{ text: `📋 ${totp.code}`, copy_text: { text: totp.code }, style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.COPY }]] }
        });
        return;
    }

    if (userState[chatId] && userState[chatId].startsWith('WAITING_WD_ACC_')) {
        const method = userState[chatId].split('_')[3]; userState[chatId] = `WAITING_WD_AMT_${method}_${text}`;
        bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.MONEY, '💰')} ENTER AMOUNT TO WITHDRAW (MIN: ${settings.minWithdraw}):</b>`, { parse_mode: 'HTML' }); return;
    }
    if (userState[chatId] && userState[chatId].startsWith('WAITING_WD_AMT_')) {
        const parts = userState[chatId].split('_'); const method = parts[3]; const acc = parts[4]; const amount = parseFloat(text); userState[chatId] = null;
        if (isNaN(amount) || amount < settings.minWithdraw) return bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.ERROR, '❌')} INVALID AMOUNT. MIN WITHDRAW IS ${settings.minWithdraw}.</b>`, { parse_mode: 'HTML' });
        const user = await User.findOne({ telegramId: String(chatId) });
        if (amount > user.balance) return bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.ERROR, '❌')} INSUFFICIENT BALANCE.</b>`, { parse_mode: 'HTML' });
        user.balance = parseFloat((user.balance - amount).toFixed(2)); await user.save();
        const wd = await Withdraw.create({ userId: String(chatId), method, account: acc, amount });
        bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WD_WAITING, '⏳')} WITHDRAWAL REQUESTED!\nAMOUNT: ${amount} TK\nMETHOD: ${method.toUpperCase()}</b>`, { parse_mode: 'HTML' });
        ADMIN_IDS.forEach(adminId => {
            bot.sendMessage(adminId, `<b>🔔 NEW WITHDRAWAL REQUEST!\nUSER: <code>${chatId}</code>\nAMOUNT: ${amount} TK\nMETHOD: ${method.toUpperCase()}\nACCOUNT: <code>${acc}</code></b>`, {
                parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '✅ APPROVE', callback_data: `wd_app_${wd._id}`, style: 'success' }, { text: '❌ REJECT', callback_data: `wd_rej_${wd._id}`, style: 'danger' }]] }
            }).catch(()=>{});
        }); return;
    }

    // ----------- Admin States -----------
    if (adminState[chatId]) {
        const st = adminState[chatId];
        if (st.startsWith('WAITING_BLK_COUNTRY_')) {
            const rest = st.replace('WAITING_BLK_COUNTRY_', '');
            const sepIdx = rest.indexOf('_');
            const panelName = rest.slice(0, sepIdx);
            const site = rest.slice(sepIdx + 1);
            const parts = text.split(',');
            if(parts.length < 2) return bot.sendMessage(chatId, "<b>❌ INVALID FORMAT.\n\nExample: BD, Bangladesh</b>", {parse_mode: 'HTML'});
            const short = parts[0].trim().toLowerCase(); const name = parts[1].trim();
            adminState[chatId] = `WAITING_BLK_TXT_${panelName}_${site}_${short}_${name}`;
            const fileHint = panelName.toLowerCase() === 'ivasms'
                ? '📂 NOW UPLOAD THE <b>.XLSX</b> FILE (iVAS SMS My Numbers format):'
                : '📂 NOW UPLOAD THE <b>.TXT</b> FILE CONTAINING NUMBERS (One per line):';
            bot.sendMessage(chatId, `<b>✅ PANEL: ${panelName.toUpperCase()} | COUNTRY: ${name.toUpperCase()} (${short.toUpperCase()})\n\n${fileHint}</b>`, {parse_mode: 'HTML'});
            return;
        }
        if (st === 'WAITING_BROADCAST_MSG') {
            adminState[chatId] = 'WAITING_BROADCAST_BTN'; broadcastData = { msgId: msg.message_id, type: msg.text ? 'text' : 'media', text: msg.text };
            bot.sendMessage(chatId, `<b>MESSAGE SAVED! NOW SEND INLINE BUTTON (FORMAT: BUTTON TEXT - URL) OR TYPE SKIP TO SEND WITHOUT BUTTON.</b>`, { parse_mode: 'HTML' }); return;
        }
        if (st === 'WAITING_BROADCAST_BTN') {
            adminState[chatId] = null; let kb = null;
            if (text !== 'SKIP' && text.includes('-')) { const p = text.split('-'); kb = { inline_keyboard: [[{ text: p[0].trim().toUpperCase(), url: p[1].trim(), style: 'primary' }]] }; }
            bot.sendMessage(chatId, `<b>🚀 BROADCAST STARTING...</b>`, {parse_mode: 'HTML'});
            const users = await User.find(); let sent = 0;
            for (let u of users) {
                try {
                    if (broadcastData.type === 'text') { let finalMsg = `<b>${tge(CUSTOM_EMOJIS.BROADCAST_MSG.BELL, '🔔')} OTP EMPIRE ANNOUNCEMENT ${tge(CUSTOM_EMOJIS.BROADCAST_MSG.MEGAPHONE, '📢')}\n\n${broadcastData.text}</b>`; await bot.sendMessage(u.telegramId, finalMsg, { reply_markup: kb, parse_mode: 'HTML' }); } 
                    else { await bot.copyMessage(u.telegramId, chatId, broadcastData.msgId, { reply_markup: kb }); }
                    sent++;
                } catch(e) {}
            }
            bot.sendMessage(chatId, `<b>✅ BROADCAST COMPLETE! SENT TO ${sent} USERS.</b>`, {parse_mode: 'HTML'}); return;
        }
        if (st === 'WAITING_USER_SEARCH') {
            adminState[chatId] = null; let searchQ = isNaN(text) ? { username: text.replace('@', '') } : { telegramId: text }; const u = await User.findOne(searchQ);
            if (!u) return bot.sendMessage(chatId, "<b>❌ USER NOT FOUND.</b>", {parse_mode: 'HTML'});
            const today = new Date(); today.setHours(0,0,0,0); const queryUserId = { $in: [u.telegramId, String(u.telegramId), Number(u.telegramId)] };
            const tOtp = await Order.countDocuments({ userId: queryUserId, status: 'completed' }); const tdOtp = await Order.countDocuments({ userId: queryUserId, status: 'completed', createdAt: { $gte: today } });
            const wds = await Withdraw.aggregate([{ $match: { userId: String(u.telegramId), status: 'approved' } }, { $group: { _id: null, total: { $sum: '$amount' } } }]); const totalWd = wds.length > 0 ? wds[0].total : 0;
            const uMsg = `<b>👤 USER INFO\n\nID: <code>${u.telegramId}</code>\nUSERNAME: @${(u.username||'N/A').toUpperCase()}\nJOINED: ${new Date(u.joinedAt).toLocaleDateString()}\nSTATUS: ${u.isBanned ? '🔴 BANNED' : '🟢 ACTIVE'}\n\nTOTAL OTP: ${tOtp}\nTODAY OTP: ${tdOtp}\nAVAILABLE BALANCE: ${u.balance.toFixed(2)} TK\nTOTAL WITHDRAWN: ${totalWd} TK</b>`;
            const actionBtn = u.isBanned ? [{ text: '✅ UNBAN USER', callback_data: `unban_${u.telegramId}`, style: 'success' }] : [{ text: '🚫 BAN USER', callback_data: `ban_${u.telegramId}`, style: 'danger' }];
            bot.sendMessage(chatId, uMsg, { parse_mode: 'HTML', reply_markup: { inline_keyboard: [actionBtn] } }); return;
        }

        adminState[chatId] = null;
        try {
            if (st.startsWith('WAITING_FOR_API_')) {
                const pName = st.replace('WAITING_FOR_API_', ''); let panIndex = settings.panels.findIndex(p => p.name === pName);
                if(panIndex > -1) { settings.panels[panIndex].apiKey = text.trim(); await Settings.updateOne({ id: 'main' }, { panels: settings.panels }); bot.sendMessage(chatId, `<b>✅ API KEY SET FOR ${pName.toUpperCase()}!</b>`, {parse_mode: 'HTML'}); }
            } else if (st.startsWith('WAITING_FOR_RANGE_DATA_')) {
                const parts = st.replace('WAITING_FOR_RANGE_DATA_', '').split('_'); const siteName = parts[0]; const panelName = parts.slice(1).join('_');
                const inputParts = text.split(',');
                if (inputParts.length >= 2) { 
                    let cShort = inputParts[0].trim().toLowerCase(); let rid = inputParts[1].trim(); let cDisplayName = inputParts.length >= 3 ? inputParts[2].trim() : '';
                    await Range.findOneAndUpdate({ rid: rid }, { countryShortName: cShort, siteName: siteName, panel: panelName, countryDisplayName: cDisplayName }, { upsert: true });
                    bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.SUCCESS, '✅')} RANGE ADDED SUCCESSFULLY!</b>`, {parse_mode: 'HTML'}); 
                } else { bot.sendMessage(chatId, `<b>❌ INVALID FORMAT. PLEASE USE: CountryShortName, RangeID, CountryDisplayName (Optional)\nExample: BD, 1234, Bangladesh</b>`, {parse_mode: 'HTML'}); }
            } else if (st === 'CFG_OTP_GRP_ID') { await Settings.updateOne({ id: 'main' }, { otpGroupId: text.trim() }); bot.sendMessage(chatId, `<b>✅ OTP FORWARDING GROUP ID UPDATED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_TRAFFIC_LNK') { await Settings.updateOne({ id: 'main' }, { liveTrafficLink: text.trim() }); bot.sendMessage(chatId, `<b>✅ LIVE TRAFFIC LINK UPDATED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_SUP_LNK') { await Settings.updateOne({ id: 'main' }, { supportLink: text.trim() }); bot.sendMessage(chatId, `<b>✅ SUPPORT LINK UPDATED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_GRP_CH_LNK') { await Settings.updateOne({ id: 'main' }, { groupChannelLink: text.trim() }); bot.sendMessage(chatId, `<b>✅ GROUP CHANNEL LINK UPDATED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_ADD_CH') { await Settings.updateOne({ id: 'main' }, { $push: { forceChannels: text.trim() } }); bot.sendMessage(chatId, `<b>✅ CHANNEL ADDED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_OTP_RATE') { await Settings.updateOne({ id: 'main' }, { otpRate: parseFloat(text) }); bot.sendMessage(chatId, `<b>✅ RATE UPDATED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_MIN_WD') { await Settings.updateOne({ id: 'main' }, { minWithdraw: parseFloat(text) }); bot.sendMessage(chatId, `<b>✅ MIN WITHDRAW UPDATED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_ADD_WD_METHOD') { await Settings.updateOne({ id: 'main' }, { $push: { withdrawMethods: text.trim() } }); bot.sendMessage(chatId, `<b>✅ METHOD ADDED.</b>`, {parse_mode: 'HTML'});
            } else if (st === 'CFG_MULTI_NUM_COUNT') { 
                const count = parseInt(text); if (isNaN(count) || count < 1) return bot.sendMessage(chatId, `<b>❌ INVALID NUMBER. MUST BE >= 1.</b>`, {parse_mode: 'HTML'});
                await Settings.updateOne({ id: 'main' }, { multiNumberCount: count }); bot.sendMessage(chatId, `<b>✅ MULTI-NUMBER COUNT SET TO ${count}.</b>`, {parse_mode: 'HTML'});
            }
        } catch (err) { bot.sendMessage(chatId, `<b>❌ ERROR:\n${escapeHtml(err.message)}</b>`, {parse_mode: 'HTML'}); }
        return;
    }
});

async function sendSiteSelection(chatId, messageId = null) {
    if (!(await checkForceChannels(chatId))) return;
    const sites = loadSites(); if (sites.length === 0) return bot.sendMessage(chatId, "<b>NO SERVICES AVAILABLE.</b>", {parse_mode: 'HTML'});
    let activeSites = []; for (let s of sites) { let count = await Range.countDocuments({ siteName: s.name }); if (count > 0) activeSites.push(s); }
    if (activeSites.length === 0) return bot.sendMessage(chatId, "<b>NO SERVICES AVAILABLE (NO RANGES ADDED).</b>", {parse_mode: 'HTML'});
    let buttons = activeSites.map(s => ({ text: `🌐 ${s.name.toUpperCase()}`, callback_data: `sel_site_${s.name}`, style: "primary", icon_custom_emoji_id: getSiteCustomEmojiId(s) }));
    const opts = { parse_mode: 'HTML', reply_markup: { inline_keyboard: buildGrid(buttons, 2) } };
    if (messageId) bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.GLOBE, '🌍')} SELECT A SERVICE:</b>`, { chat_id: chatId, message_id: messageId, ...opts }).catch(()=>{}); else bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.GLOBE, '🌍')} SELECT A SERVICE:</b>`, opts);
}

// ------------------------------------------
// MULTI-PANEL GET NUMBER TRIGGER
// ------------------------------------------
async function triggerGetNumber(chatId, range, msgIdToEdit = null) {
    const settings = await Settings.findOne({ id: 'main' });
    const count = settings.multiNumberCount || 1;
    const panelConf = settings.panels.find(p => p.name.toLowerCase() === String(range.panel).toLowerCase());
    
    if (!panelConf || !panelConf.apiKey || !panelConf.isActive) {
        if (msgIdToEdit) bot.editMessageText(`<b>❌ PANEL OFFLINE OR API NOT SET.</b>`, { chat_id: chatId, message_id: msgIdToEdit, parse_mode: 'HTML' }).catch(()=>{});
        else bot.sendMessage(chatId, `<b>❌ PANEL OFFLINE OR API NOT SET.</b>`, { parse_mode: 'HTML' }).catch(()=>{});
        return;
    }

    const pLow = panelConf.name.toLowerCase();
    const isMknetwork = pLow === 'mknetwork';
    const isZenex = pLow === 'zenexnetwork';
    const isLamix = pLow === 'lamix';
    const isIvasms = pLow === 'ivasms';
    const isFastX = pLow === 'fastxotp';
    const isXeron = pLow === 'xeron';
    const isSl = pLow === 'slvirtualnumber';

    let currentMsgId = msgIdToEdit;
    if (currentMsgId) { await bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.LOADING, '🔄')} GENERATING NUMBER...</b>`, { chat_id: chatId, message_id: currentMsgId, parse_mode: 'HTML' }).catch(()=>{}); } 
    else { const m = await bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.LOADING, '🔄')} GENERATING NUMBER...</b>`, { parse_mode: 'HTML' }).catch(()=>{}); if (m) currentMsgId = m.message_id; }

    const siteData = loadSites().find(s => s.name === range.siteName) || MASTER_SITES.find(s => s.name === range.siteName);

    if (isLamix || isIvasms) {
        let numbersData = [];
        for (let i = 0; i < count; i++) {
            const availableNum = await BulkNumber.findOneAndUpdate({ siteName: range.siteName, countryShortName: range.countryShortName, status: 'available' }, { status: 'in_use' }, { new: true });
            if (availableNum) { numbersData.push({ num: availableNum.number }); await Order.create({ userId: String(chatId), number: availableNum.number }); }
        }
        if (numbersData.length === 0) return bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.ERROR, '❌')} BULK NUMBER OUT OF STOCK FOR THIS SERVICE.</b>`, { chat_id: chatId, message_id: currentMsgId, parse_mode: 'HTML' }).catch(()=>{});
        const sampleNum = numbersData[0].num; let detectedShort = getCountryShortName(sampleNum); const dynFlagDb = loadFlags().find(f => f.countryShortName === detectedShort.toLowerCase());
        let countryName = range.countryDisplayName ? range.countryDisplayName.toUpperCase() : ((dynFlagDb && dynFlagDb.countryFullName) ? dynFlagDb.countryFullName.toUpperCase() : (range.countryShortName !== 'AUTO' ? range.countryShortName.toUpperCase() : detectedShort.toUpperCase()));
        let numStatus = {}; numbersData.forEach(n => numStatus[n.num] = 'waiting');
        messageNumbersTracker.set(currentMsgId, { numStatus: numStatus, rangeData: range, siteData: siteData, countryName: countryName, detectedShort: detectedShort, dynFlagDb: dynFlagDb, settingsLink: settings.liveTrafficLink });
        updateMainMessage(chatId, currentMsgId);
        for (let item of numbersData) {
            if (isIvasms) checkOTP_Ivasms(chatId, currentMsgId, item.num, range, siteData, panelConf);
            else checkOTP_Lamix(chatId, currentMsgId, item.num, range, siteData, panelConf);
        }
        return;
    }

    let apiHeaders = {}; let reqPayload = {}; let reqUrl = `${panelConf.apiUrl}/getnum`;
    if (isMknetwork) {
        const mkBase = resolveMkBaseUrl(panelConf.apiUrl);
        apiHeaders = { 'mknetwork-key': panelConf.apiKey, 'Content-Type': 'application/json' };
        reqPayload = { range: String(range.rid).trim() };
        reqUrl = `${mkBase}/getnum/number`;
    } 
    else if (isZenex) { apiHeaders = { 'mapikey': panelConf.apiKey, 'Content-Type': 'application/json' }; reqPayload = { range: range.rid, is_national: false, remove_plus: false }; } 
    else if (isFastX) { apiHeaders = { 'X-API-Key': panelConf.apiKey, 'Content-Type': 'application/json' }; reqPayload = { range: range.rid }; }
    else if (isXeron) { apiHeaders = { 'Content-Type': 'application/json' }; reqPayload = { range: range.rid }; reqUrl = `${panelConf.apiUrl}/${panelConf.apiKey}/@public/api/getnum`; }
    else if (isSl) {
        const slBase = resolveSlBaseUrl(panelConf.apiUrl);
        apiHeaders = { 'X-API-KEY': panelConf.apiKey, 'Content-Type': 'application/json', 'Accept': 'application/json' };
        const rawRid = String(range.rid || '').trim();
        const countryCode = (range.countryShortName && range.countryShortName.toLowerCase() !== 'auto') ? range.countryShortName.toUpperCase() : undefined;
        const serviceName = (range.siteName && range.siteName.toLowerCase() !== 'auto') ? range.siteName.toUpperCase() : 'ANY (All Services)';
        reqPayload = { service: serviceName, ...(countryCode ? { countryCode } : {}), ...(rawRid ? { rangePrefix: rawRid } : {}) };
        reqUrl = `${slBase}/rent`;
    }
    else { apiHeaders = { 'mauthapi': panelConf.apiKey }; reqPayload = { rid: range.rid }; }

    const numbersData = []; 
    for (let i = 0; i < count; i++) {
        try {
            const res = await axios.post(reqUrl, reqPayload, { headers: apiHeaders, timeout: 8000 });
            if (isSl) {
                const d = res.data?.data;
                const rawNum = d?.phoneNumber || d?.number || res.data?.phoneNumber || '';
                if (res.data?.status === 'success' && rawNum) {
                    const num = String(rawNum).replace(/\D/g, '');
                    if (num.length >= 6) {
                        numbersData.push({ num, rentalId: d?.rentalId || '' });
                        await Order.create({ userId: String(chatId), number: num });
                    }
                } else {
                    console.warn("⚠️ SL RENT FAILED:", res.status, JSON.stringify(res.data || ''));
                }
            } else if (res.data?.meta?.code === 200) {
                if (isMknetwork) { const num = String(res.data.data.full_number || res.data.data.number).replace(/\D/g, ''); numbersData.push({ num, reqId: res.data.data.request_id }); await Order.create({ userId: String(chatId), number: num }); } 
                else { const num = String(res.data.data.full_number || res.data.data.no_plus_number).replace(/\D/g, ''); numbersData.push({ num }); await Order.create({ userId: String(chatId), number: num }); }
            } else if (isMknetwork) {
                console.warn("⚠️ MKNETWORK GETNUM NON-200:", JSON.stringify(res.data));
            }
        } catch (err) {
            if (isSl) {
                console.warn("❌ SL ERROR:", err.response?.status || err.code, JSON.stringify(err.response?.data || err.message || ''));
            } else if (isMknetwork) {
                logMkOnce('GETNUM', err);
            }
        }
    }

    if (numbersData.length === 0) return bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.ERROR, '❌')} ALL NUMBERS OUT OF STOCK.</b>`, { chat_id: chatId, message_id: currentMsgId, parse_mode: 'HTML' }).catch(()=>{});

    const sampleNum = numbersData[0].num; const detectedShort = getCountryShortName(sampleNum); const dynFlagDb = loadFlags().find(f => f.countryShortName === detectedShort.toLowerCase());
    const countryName = range.countryDisplayName ? range.countryDisplayName.toUpperCase() : ((dynFlagDb && dynFlagDb.countryFullName) ? dynFlagDb.countryFullName.toUpperCase() : (range.countryShortName !== 'AUTO' ? range.countryShortName.toUpperCase() : detectedShort.toUpperCase()));

    let numStatus = {}; numbersData.forEach(n => numStatus[n.num] = 'waiting');
    messageNumbersTracker.set(currentMsgId, { numStatus: numStatus, rangeData: range, siteData: siteData, countryName: countryName, detectedShort: detectedShort, dynFlagDb: dynFlagDb, settingsLink: settings.liveTrafficLink });
    updateMainMessage(chatId, currentMsgId);

    for (let item of numbersData) {
        if (isMknetwork) checkOTP_Mknetwork(chatId, currentMsgId, item.num, range, siteData, item.reqId, panelConf);
        else if (isSl) {
            if (item.rentalId) rentalMetaMap.set(item.num, { rentalId: item.rentalId, panelName: panelConf.name });
            checkOTP_Slvirtualnumber(chatId, currentMsgId, item.num, range, siteData, item.rentalId, panelConf);
        }
        else checkOTP(chatId, currentMsgId, item.num, range, siteData);
    }
}

// ==========================================
// INLINE BUTTON HANDLERS
// ==========================================
bot.on('callback_query', async (query) => {
    const chatId = query.message.chat.id; const msgId = query.message.message_id; const data = query.data; const settings = await Settings.findOne({ id: 'main' });

    if (data.startsWith('iv_chk_')) {
        const rest = data.replace('iv_chk_', '');
        const sep = rest.indexOf('_');
        const trackerMsgId = parseInt(rest.slice(0, sep), 10);
        const targetNum = rest.slice(sep + 1).replace(/\D/g, '');
        const panelConf = settings.panels.find(p => p.name.toLowerCase() === 'ivasms');
        if (!panelConf || !panelConf.apiKey || !panelConf.isActive) return bot.answerCallbackQuery(query.id, { text: "iVASMS offline/API missing.", show_alert: true });

        const sessionKey = `${trackerMsgId}_${targetNum}`;
        const session = ivasmsSessions.get(sessionKey);
        const tracker = messageNumbersTracker.get(trackerMsgId);

        if (session && Date.now() < session.backoffUntil) {
            const left = Math.ceil((session.backoffUntil - Date.now()) / 1000);
            return bot.answerCallbackQuery(query.id, { text: `Rate limit! Try in ${left}s.`, show_alert: true });
        }

        try {
            const msgs = await fetchIvasmsMessagesOnce(targetNum, panelConf);
            if (!msgs.length) return bot.answerCallbackQuery(query.id, { text: "No OTP received yet.", show_alert: false });

            if (session) {
                const gotNew = await processIvasmsMessages(session.chatId, session.messageId, targetNum, session.rangeData, session.siteData, settings, msgs, session.seenSigs);
                if (gotNew) session.gotAtLeastOne = true;
                return bot.answerCallbackQuery(query.id, { text: gotNew ? "New OTP found!" : "Already delivered.", show_alert: false });
            }

            const latest = msgs[0];
            const code = extractRealOTP(String(latest.message || ''));
            await bot.sendMessage(chatId, `<b>📩 +${targetNum}</b>\n<blockquote>${escapeHtml(String(latest.message || ''))}</blockquote>`, {
                parse_mode: 'HTML',
                reply_markup: { inline_keyboard: [[{ text: `📋 ${code}`, copy_text: { text: code }, style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.COPY }]] }
            }).catch(()=>{});
            if (tracker && tracker.numStatus[targetNum] === 'waiting') { tracker.numStatus[targetNum] = 'success'; updateMainMessage(chatId, trackerMsgId); }
            return bot.answerCallbackQuery(query.id, { text: "OTP checked!", show_alert: false });
        } catch (err) {
            if (err.response?.status === 429 && session) {
                const retrySec = parseInt(err.response?.headers?.['retry-after'] || err.response?.data?.retry_after || 15, 10);
                session.backoffUntil = Date.now() + (isNaN(retrySec) ? 15 : Math.min(retrySec, 60)) * 1000;
            }
            return bot.answerCallbackQuery(query.id, { text: "Check failed / rate limited.", show_alert: true });
        }
    }

    if (data === 'check_joined') {
        if (await checkForceChannels(chatId)) { bot.deleteMessage(chatId, msgId).catch(()=>{}); bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.SUCCESS, '✅')} SUCCESSFULLY JOINED! WELCOME!\nSEND /START TO CONTINUE.</b>`, { parse_mode: 'HTML' }); } 
        else { bot.answerCallbackQuery(query.id, { text: "⚠️ You haven't joined all channels yet!", show_alert: true }); }
        return;
    }

    if (data.startsWith('ban_') && isAdmin(chatId)) { await User.updateOne({ telegramId: String(data.replace('ban_', '')) }, { isBanned: true }); bot.answerCallbackQuery(query.id, { text: "USER BANNED!", show_alert: true }); }
    if (data.startsWith('unban_') && isAdmin(chatId)) { await User.updateOne({ telegramId: String(data.replace('unban_', '')) }, { isBanned: false }); bot.answerCallbackQuery(query.id, { text: "USER UNBANNED!", show_alert: true }); }

    if (data === 'user_withdraw') { let kb = settings.withdrawMethods.map(m => ([{ text: `💳 ${String(m).toUpperCase()}`, callback_data: `wd_m_${m}`, style: 'primary', icon_custom_emoji_id: getPayEmoji(m) }])); bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.MONEY, '💳')} SELECT PAYMENT METHOD:</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('wd_m_')) { const method = data.replace('wd_m_', ''); userState[chatId] = `WAITING_WD_ACC_${method}`; bot.sendMessage(chatId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.MEMO, '📝')} SEND YOUR ${method.toUpperCase()} ACCOUNT NUMBER/ID:</b>`, { parse_mode: 'HTML' }); bot.deleteMessage(chatId, msgId).catch(()=>{}); }
    if (data.startsWith('wd_app_') && isAdmin(chatId)) { const wd = await Withdraw.findByIdAndUpdate(data.replace('wd_app_', ''), { status: 'approved' }); bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WD_SUCCESS, '✅')} APPROVED WITHDRAWAL FOR ${wd.amount} TK TO ${String(wd.method).toUpperCase()}.</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML' }).catch(()=>{}); bot.sendMessage(wd.userId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WD_SUCCESS, '✅')} WITHDRAWAL APPROVED!\nAMOUNT: ${wd.amount} TK HAS BEEN SENT TO YOUR ${String(wd.method).toUpperCase()} ACCOUNT.</b>`, { parse_mode: 'HTML' }); }
    if (data.startsWith('wd_rej_') && isAdmin(chatId)) { const wd = await Withdraw.findByIdAndUpdate(data.replace('wd_rej_', ''), { status: 'rejected' }); let uRefund = await User.findOne({ telegramId: String(wd.userId) }); if(uRefund) { uRefund.balance = parseFloat((uRefund.balance + wd.amount).toFixed(2)); await uRefund.save(); } bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WD_REJECT, '❌')} REJECTED WITHDRAWAL FOR ${wd.amount} TK.</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML' }).catch(()=>{}); bot.sendMessage(wd.userId, `<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.WD_REJECT, '❌')} WITHDRAWAL REJECTED!\nAMOUNT: ${wd.amount} TK REFUNDED TO BALANCE.</b>`, { parse_mode: 'HTML' }); }

    if (data === 'admin_stats' && isAdmin(chatId)) { const today = new Date(); today.setHours(0,0,0,0); const tUsers = await User.countDocuments(); const tOtp = await Order.countDocuments({ status: 'completed' }); const tdOtp = await Order.countDocuments({ status: 'completed', createdAt: { $gte: today } }); const agg = await User.aggregate([{ $group: { _id: null, total: { $sum: '$balance' } } }]); const tBal = agg.length > 0 ? agg[0].total : 0; bot.editMessageText(`<b>📊 GLOBAL STATISTICS\n\nTOTAL USERS: ${tUsers}\nTOTAL OTPS: ${tOtp}\nTODAY OTPS: ${tdOtp}\nTOTAL USER BALANCE: ${tBal.toFixed(2)} TK</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]] }}); }
    if (data === 'admin_user_manage' && isAdmin(chatId)) { bot.editMessageText(`<b>👥 MANAGE USERS</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [ [{ text: '📝 DOWNLOAD USER LIST', callback_data: 'admin_dl_users', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.MEMO }], [{ text: '🔍 SEARCH USER', callback_data: 'admin_search_user', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.USER }], [{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }] ]}}).catch(()=>{}); }
    if (data === 'admin_search_user' && isAdmin(chatId)) { adminState[chatId] = 'WAITING_USER_SEARCH'; bot.sendMessage(chatId, "<b>SEND USER ID OR USERNAME (WITHOUT @):</b>", {parse_mode: 'HTML'}); }
    if (data === 'admin_dl_users' && isAdmin(chatId)) { const users = await User.find(); let txt = "ID | Username | Balance | Banned\n"; users.forEach(u => txt += `${u.telegramId} | ${u.username||'N/A'} | ${u.balance.toFixed(2)} | ${u.isBanned}\n`); bot.sendDocument(chatId, Buffer.from(txt), { }, { filename: 'Users_List.txt', contentType: 'text/plain' }).catch(()=>{}); bot.answerCallbackQuery(query.id); }
    if (data === 'admin_broadcast_init' && isAdmin(chatId)) { adminState[chatId] = 'WAITING_BROADCAST_MSG'; bot.sendMessage(chatId, "<b>📢 SEND THE MESSAGE, PHOTO, OR VIDEO YOU WANT TO BROADCAST:</b>", {parse_mode: 'HTML'}); }
    if (data === 'admin_panel_main' && isAdmin(chatId)) { bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.GEAR, '⚙️')} ADMIN CONTROL PANEL</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [ [{ text: '📈 AD STATS', callback_data: 'admin_stats', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.MY_STATS }, { text: '👥 USER MANAGE', callback_data: 'admin_user_manage', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.USER }], [{ text: '🎛️ MANAGE PANELS', callback_data: 'admin_manage_panels', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.GEAR }, { text: '🌐 MANAGE SITES', callback_data: 'admin_manage_sites', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.UI_ELEMENTS.GEAR }], [{ text: '⚙️ MANAGE RANGES', callback_data: 'admin_manage_ranges', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.BOTTOM_BAR.MY_STATS }], [{ text: '📢 CL / GRP', callback_data: 'admin_cfg_channels', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP }, { text: '💳 PAY MANAGE', callback_data: 'admin_cfg_pay', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.WITHDRAW }], [{ text: '📢 BROADCAST', callback_data: 'admin_broadcast_init', style: "danger", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.GROUP }] ]}}).catch(()=>{}); }

    if (data === 'admin_cfg_channels' && isAdmin(chatId)) { bot.editMessageText(`<b>📢 CHANNEL & GROUP SETTINGS</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [ [{ text: '🆔 SET FORWARDING ID', callback_data: 'cfg_otp_grp_id', style: 'primary' }, { text: '📡 SET TRAFFIC LINK', callback_data: 'cfg_traffic_lnk', style: 'primary' }], [{ text: '🎧 SET SUPPORT LINK', callback_data: 'cfg_sup_lnk', style: 'primary' }, { text: '👥 SET GRP CH LINK', callback_data: 'cfg_grp_ch_lnk', style: 'primary' }], [{ text: '➕ ADD FORCE CHANNEL', callback_data: 'cfg_add_ch', style: 'success' }, { text: '⚙️ MANAGE CHANNELS', callback_data: 'cfg_list_ch', style: 'danger' }], [{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }] ]}}).catch(()=>{}); }
    if (data === 'cfg_otp_grp_id' && isAdmin(chatId)) { adminState[chatId] = 'CFG_OTP_GRP_ID'; bot.sendMessage(chatId, "<b>SEND OTP FORWARDING GROUP ID (E.G., -10012345):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_traffic_lnk' && isAdmin(chatId)) { adminState[chatId] = 'CFG_TRAFFIC_LNK'; bot.sendMessage(chatId, "<b>SEND LIVE TRAFFIC INVITE LINK (E.G., HTTPS://T.ME/...):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_sup_lnk' && isAdmin(chatId)) { adminState[chatId] = 'CFG_SUP_LNK'; bot.sendMessage(chatId, "<b>SEND SUPPORT USER/GROUP LINK (E.G., HTTPS://T.ME/ADMIN):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_grp_ch_lnk' && isAdmin(chatId)) { adminState[chatId] = 'CFG_GRP_CH_LNK'; bot.sendMessage(chatId, "<b>SEND GROUP CHANNEL LINK (E.G., HTTPS://T.ME/...):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_add_ch' && isAdmin(chatId)) { adminState[chatId] = 'CFG_ADD_CH'; bot.sendMessage(chatId, "<b>SEND CHANNEL USERNAME TO FORCE JOIN (E.G., @MYCHANNEL):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_list_ch' && isAdmin(chatId)) { if (settings.forceChannels.length === 0) return bot.answerCallbackQuery(query.id, { text: "No channels found.", show_alert: true }); let kb = settings.forceChannels.map((ch, i) => ([{ text: `🗑️ DELETE ${String(ch).toUpperCase()}`, callback_data: `cfg_del_ch_${i}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '🔙 BACK', callback_data: 'admin_cfg_channels', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageText(`<b>🗑️ DELETE FORCE CHANNELS</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('cfg_del_ch_') && isAdmin(chatId)) { const idx = parseInt(data.replace('cfg_del_ch_', '')); settings.forceChannels.splice(idx, 1); await Settings.updateOne({ id: 'main' }, { forceChannels: settings.forceChannels }); bot.answerCallbackQuery(query.id, { text: "CHANNEL DELETED!" }); if (settings.forceChannels.length === 0) return bot.editMessageText(`<b>📢 CHANNEL & GROUP SETTINGS</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]] } }).catch(()=>{}); let kb = settings.forceChannels.map((ch, i) => ([{ text: `🗑️ DELETE ${String(ch).toUpperCase()}`, callback_data: `cfg_del_ch_${i}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '🔙 BACK', callback_data: 'admin_cfg_channels', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageReplyMarkup({ inline_keyboard: kb }, { chat_id: chatId, message_id: msgId }).catch(()=>{}); }
    if (data === 'admin_cfg_pay' && isAdmin(chatId)) { bot.editMessageText(`<b>💳 PAYMENT SETTINGS\nRATE: ${settings.otpRate} | MIN WD: ${settings.minWithdraw} | MULTI NUM: ${settings.multiNumberCount}</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [ [{ text: '💰 SET OTP RATE', callback_data: 'cfg_otp_rate', style: 'primary' }, { text: '📉 SET MIN WITHDRAW', callback_data: 'cfg_min_wd', style: 'primary' }], [{ text: '🔢 SET MULTI NUMBER COUNT', callback_data: 'cfg_multi_num_count', style: 'primary' }], [{ text: '➕ ADD WD METHOD', callback_data: 'cfg_add_wd_method', style: 'success' }, { text: '💳 MANAGE METHODS', callback_data: 'cfg_list_wd', style: 'danger' }], [{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }] ]}}).catch(()=>{}); }
    if (data === 'cfg_otp_rate' && isAdmin(chatId)) { adminState[chatId] = 'CFG_OTP_RATE'; bot.sendMessage(chatId, "<b>SEND AMOUNT USER EARNS PER OTP:</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_min_wd' && isAdmin(chatId)) { adminState[chatId] = 'CFG_MIN_WD'; bot.sendMessage(chatId, "<b>SEND MINIMUM WITHDRAW AMOUNT:</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_add_wd_method' && isAdmin(chatId)) { adminState[chatId] = 'CFG_ADD_WD_METHOD'; bot.sendMessage(chatId, "<b>SEND NEW WITHDRAW METHOD NAME (E.G., ROCKET):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_multi_num_count' && isAdmin(chatId)) { adminState[chatId] = 'CFG_MULTI_NUM_COUNT'; bot.sendMessage(chatId, "<b>SEND NUMBER OF NUMBERS TO GENERATE AT ONCE (E.G., 2):</b>", {parse_mode: 'HTML'}); }
    if (data === 'cfg_list_wd' && isAdmin(chatId)) { if (settings.withdrawMethods.length === 0) return bot.answerCallbackQuery(query.id, { text: "No methods found.", show_alert: true }); let kb = settings.withdrawMethods.map((m, i) => ([{ text: `🗑️ DELETE ${String(m).toUpperCase()}`, callback_data: `cfg_del_wd_${i}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '🔙 BACK', callback_data: 'admin_cfg_pay', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageText(`<b>🗑️ DELETE WITHDRAW METHOD</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('cfg_del_wd_') && isAdmin(chatId)) { const idx = parseInt(data.replace('cfg_del_wd_', '')); settings.withdrawMethods.splice(idx, 1); await Settings.updateOne({ id: 'main' }, { withdrawMethods: settings.withdrawMethods }); bot.answerCallbackQuery(query.id, { text: "METHOD DELETED!" }); if (settings.withdrawMethods.length === 0) return bot.editMessageText(`<b>💳 PAYMENT SETTINGS</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]] } }).catch(()=>{}); let kb = settings.withdrawMethods.map((m, i) => ([{ text: `🗑️ DELETE ${String(m).toUpperCase()}`, callback_data: `cfg_del_wd_${i}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '🔙 BACK', callback_data: 'admin_cfg_pay', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageReplyMarkup({ inline_keyboard: kb }, { chat_id: chatId, message_id: msgId }).catch(()=>{}); }

    if (data === 'admin_manage_panels' && isAdmin(chatId)) {
        let kb = settings.panels.map(p => ([{ text: `${p.name.toUpperCase()} ${p.isActive ? '✅ ON' : '❌ OFF'}`, callback_data: `cfg_pan_${p.name}`, style: 'primary', icon_custom_emoji_id: p.isActive ? CUSTOM_EMOJIS.UI_ELEMENTS.ON : CUSTOM_EMOJIS.UI_ELEMENTS.OFF }]));
        kb.push([{ text: `🌐 GLOBAL OTP: ${settings.globalOtpEnabled ? '✅ ON' : '❌ OFF'}`, callback_data: 'toggle_global_otp', style: 'danger', icon_custom_emoji_id: settings.globalOtpEnabled ? CUSTOM_EMOJIS.UI_ELEMENTS.ON : CUSTOM_EMOJIS.UI_ELEMENTS.OFF }]);
        kb.push([{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]);
        bot.editMessageText(`<b>🎛️ MANAGE PANELS</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{});
    }
    if (data === 'toggle_global_otp' && isAdmin(chatId)) { settings.globalOtpEnabled = !settings.globalOtpEnabled; await Settings.updateOne({ id: 'main' }, { globalOtpEnabled: settings.globalOtpEnabled }); bot.answerCallbackQuery(query.id, { text: `GLOBAL OTP TURNED ${settings.globalOtpEnabled ? 'ON' : 'OFF'}!` }); let kb = settings.panels.map(p => ([{ text: `${p.name.toUpperCase()} ${p.isActive ? '✅ ON' : '❌ OFF'}`, callback_data: `cfg_pan_${p.name}`, style: 'primary', icon_custom_emoji_id: p.isActive ? CUSTOM_EMOJIS.UI_ELEMENTS.ON : CUSTOM_EMOJIS.UI_ELEMENTS.OFF }])); kb.push([{ text: `🌐 GLOBAL OTP: ${settings.globalOtpEnabled ? '✅ ON' : '❌ OFF'}`, callback_data: 'toggle_global_otp', style: 'danger', icon_custom_emoji_id: settings.globalOtpEnabled ? CUSTOM_EMOJIS.UI_ELEMENTS.ON : CUSTOM_EMOJIS.UI_ELEMENTS.OFF }]); kb.push([{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageReplyMarkup({ inline_keyboard: kb }, { chat_id: chatId, message_id: msgId }).catch(()=>{}); }
    if (data.startsWith('cfg_pan_') && isAdmin(chatId)) { const pName = data.replace('cfg_pan_', ''); const pan = settings.panels.find(p => p.name === pName); if(!pan) return bot.answerCallbackQuery(query.id, { text: "Panel not found!" }); let kb = [ [{ text: `📊 STATUS: ${pan.isActive ? 'ON' : 'OFF'}`, callback_data: `tog_pan_${pan.name}`, style: 'primary', icon_custom_emoji_id: pan.isActive ? CUSTOM_EMOJIS.UI_ELEMENTS.ON : CUSTOM_EMOJIS.UI_ELEMENTS.OFF }], [{ text: '🔑 SET API KEY', callback_data: `set_api_${pan.name}`, style: 'success' }], [{ text: '🔙 BACK', callback_data: 'admin_manage_panels', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }] ]; const maskedApi = pan.apiKey ? pan.apiKey.slice(0, 5) + '...' + pan.apiKey.slice(-5) : 'NOT SET'; bot.editMessageText(`<b>🎛️ PANEL: ${pan.name.toUpperCase()}\n\nAPI KEY: <code>${maskedApi}</code></b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('tog_pan_') && isAdmin(chatId)) { const pName = data.replace('tog_pan_', ''); let panIndex = settings.panels.findIndex(p => p.name === pName); if(panIndex > -1) { settings.panels[panIndex].isActive = !settings.panels[panIndex].isActive; await Settings.updateOne({ id: 'main' }, { panels: settings.panels }); bot.answerCallbackQuery(query.id, { text: "STATUS TOGGLED!" }); const pan = settings.panels[panIndex]; let kb = [ [{ text: `📊 STATUS: ${pan.isActive ? 'ON' : 'OFF'}`, callback_data: `tog_pan_${pan.name}`, style: 'primary', icon_custom_emoji_id: pan.isActive ? CUSTOM_EMOJIS.UI_ELEMENTS.ON : CUSTOM_EMOJIS.UI_ELEMENTS.OFF }], [{ text: '🔑 SET API KEY', callback_data: `set_api_${pan.name}`, style: 'success' }], [{ text: '🔙 BACK', callback_data: 'admin_manage_panels', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }] ]; bot.editMessageReplyMarkup({ inline_keyboard: kb }, { chat_id: chatId, message_id: msgId }).catch(()=>{}); } }
    if (data.startsWith('set_api_') && isAdmin(chatId)) { const pName = data.replace('set_api_', ''); adminState[chatId] = `WAITING_FOR_API_${pName}`; bot.sendMessage(chatId, `<b>SEND API KEY FOR ${pName.toUpperCase()}:</b>`, {parse_mode: 'HTML'}); }

    if (data === 'admin_manage_sites' && isAdmin(chatId)) { const sites = loadSites(); let kb = sites.map(s => ([{ text: `🗑️ DELETE ${(s.name||'UNK').toUpperCase()}`, callback_data: `del_site_${s.name}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '➕ ADD NEW SITE', callback_data: 'admin_add_site', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.ADD }, { text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageText(`<b>🌐 MANAGE SITES</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('del_site_') && isAdmin(chatId)) { let sName = data.replace('del_site_', ''); let curSites = loadSites(); curSites = curSites.filter(s => s.name !== sName); saveSites(curSites); bot.answerCallbackQuery(query.id, { text: "SITE DELETED!" }); let kb = curSites.map(s => ([{ text: `🗑️ DELETE ${(s.name||'UNK').toUpperCase()}`, callback_data: `del_site_${s.name}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '➕ ADD NEW SITE', callback_data: 'admin_add_site', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.ADD }, { text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageReplyMarkup({ inline_keyboard: kb }, { chat_id: chatId, message_id: msgId }).catch(()=>{}); }
    if (data === 'admin_add_site' && isAdmin(chatId)) { let buttons = MASTER_SITES.map(s => ({ text: `🌐 ${s.name.toUpperCase()}`, callback_data: `add_msite_${s.name}`, style: 'primary', icon_custom_emoji_id: s.icon })); let kb = buildGrid(buttons, 2); kb.push([{ text: '🔙 BACK', callback_data: 'admin_manage_sites', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageText(`<b>🌐 SELECT A SITE TO ADD FROM JSON LIST:</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('add_msite_') && isAdmin(chatId)) { let sName = data.replace('add_msite_', ''); let siteObj = MASTER_SITES.find(s => s.name === sName); if (siteObj) { let curSites = loadSites(); if (!curSites.find(s => s.name === siteObj.name)) { curSites.push(siteObj); saveSites(curSites); bot.answerCallbackQuery(query.id, { text: "✅ SITE ADDED SUCCESSFULLY!" }); } else { bot.answerCallbackQuery(query.id, { text: "⚠️ SITE ALREADY EXISTS!", show_alert: true }); } const sites = loadSites(); let kb = sites.map(s => ([{ text: `🗑️ DELETE ${(s.name||'UNK').toUpperCase()}`, callback_data: `del_site_${s.name}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '➕ ADD NEW SITE', callback_data: 'admin_add_site', style: 'success', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.ADD }, { text: '🔙 BACK', callback_data: 'admin_panel_main', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageText(`<b>🌐 MANAGE SITES</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); } }

    if (data === 'admin_manage_ranges' && isAdmin(chatId)) {
        bot.editMessageText(`<b>⚙️ MANAGE RANGES</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [
            [{ text: '➕ ADD RANGE (API)', callback_data: 'admin_add_range_select', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.ADD }],
            [{ text: '➕ ADD BULK (LAMIX)', callback_data: 'admin_add_bulk_Lamix', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.ADD }],
            [{ text: '➕ ADD BULK (IVASMS .XLSX)', callback_data: 'admin_add_bulk_Ivasms', style: "success", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.ADD }],
            [{ text: '🗑️ DELETE RANGE', callback_data: 'admin_del_range_list', style: "danger", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }],
            [{ text: '🔙 BACK', callback_data: 'admin_panel_main', style: "primary", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]
        ]}}).catch(()=>{});
    }

    if (data.startsWith('admin_add_bulk_') && isAdmin(chatId)) {
        const panelName = data.replace('admin_add_bulk_', '');
        const sites = loadSites();
        let buttons = sites.map(s => ({ text: `🌐 ${String(s.name).toUpperCase()}`, callback_data: `adm_blk_site_${panelName}_${s.name}`, style: "primary", icon_custom_emoji_id: getSiteCustomEmojiId(s) }));
        bot.sendMessage(chatId, `<b>${panelName.toUpperCase()} BULK UPLOAD\n\nSELECT SITE:</b>`, { parse_mode: 'HTML', reply_markup: { inline_keyboard: buildGrid(buttons, 2) } });
    }
    if (data.startsWith('adm_blk_site_') && isAdmin(chatId)) {
        const rest = data.replace('adm_blk_site_', '');
        const sepIdx = rest.indexOf('_');
        const panelName = rest.slice(0, sepIdx);
        const siteName = rest.slice(sepIdx + 1);
        adminState[chatId] = `WAITING_BLK_COUNTRY_${panelName}_${siteName}`;
        bot.sendMessage(chatId, `<b>PANEL: ${panelName.toUpperCase()} | SITE: ${siteName.toUpperCase()}\n\nSEND COUNTRY SHORT CODE & NAME:\n(Example: BD, Bangladesh)</b>`, { parse_mode: 'HTML' });
    }

    if (data === 'admin_del_range_list' && isAdmin(chatId)) { const ranges = await Range.find(); if (ranges.length === 0) return bot.editMessageText(`<b>🗑️ NO RANGES FOUND.</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '🔙 BACK', callback_data: 'admin_manage_ranges', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]] } }).catch(()=>{}); let kb = ranges.map(r => ([{ text: `🗑️ DELETE ${(r.countryShortName||'').toUpperCase()} - ${(r.siteName||'').toUpperCase()} [${r.panel||'API'}]`, callback_data: `del_rng_${r._id}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '🔙 BACK', callback_data: 'admin_manage_ranges', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageText(`<b>🗑️ SELECT RANGE TO DELETE</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }).catch(()=>{}); }
    if (data.startsWith('del_rng_') && isAdmin(chatId)) { await Range.findByIdAndDelete(data.split('_')[2]); bot.answerCallbackQuery(query.id, { text: "RANGE DELETED!" }); const ranges = await Range.find(); if (ranges.length === 0) return bot.editMessageText(`<b>🗑️ NO RANGES FOUND.</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [[{ text: '🔙 BACK', callback_data: 'admin_manage_ranges', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]] } }).catch(()=>{}); let kb = ranges.map(r => ([{ text: `🗑️ DELETE ${(r.countryShortName||'').toUpperCase()} - ${(r.siteName||'').toUpperCase()} [${r.panel||'API'}]`, callback_data: `del_rng_${r._id}`, style: 'danger', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.DELETE }])); kb.push([{ text: '🔙 BACK', callback_data: 'admin_manage_ranges', style: 'primary', icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]); bot.editMessageReplyMarkup({ inline_keyboard: kb }, { chat_id: chatId, message_id: msgId }).catch(()=>{}); }
    if (data === 'admin_add_range_select' && isAdmin(chatId)) { const sites = loadSites(); let buttons = sites.map(s => ({ text: `🌐 ${String(s.name).toUpperCase()}`, callback_data: `adm_sel_site_rng_${s.name}`, style: "primary", icon_custom_emoji_id: getSiteCustomEmojiId(s) })); bot.sendMessage(chatId, `<b>SELECT A SITE TO ADD API RANGE:</b>`, { parse_mode: 'HTML', reply_markup: { inline_keyboard: buildGrid(buttons, 2) } }); }
    if (data.startsWith('adm_sel_site_rng_') && isAdmin(chatId)) { const siteName = data.replace('adm_sel_site_rng_', ''); const activePanels = settings.panels.filter(p => p.isActive && !['lamix', 'ivasms'].includes(p.name.toLowerCase())); if (activePanels.length === 0) return bot.sendMessage(chatId, `<b>❌ NO ACTIVE API PANELS FOUND!</b>`, { parse_mode: 'HTML' }); let kb = activePanels.map(p => ([{ text: `🎛️ ${String(p.name).toUpperCase()}`, callback_data: `adm_rng_pan_${siteName}_${p.name}`, style: 'primary' }])); bot.sendMessage(chatId, `<b>SELECTED SITE: ${siteName.toUpperCase()}\n\nNOW SELECT A PANEL:</b>`, { parse_mode: 'HTML', reply_markup: { inline_keyboard: kb } }); }
    if (data.startsWith('adm_rng_pan_') && isAdmin(chatId)) { const parts = data.replace('adm_rng_pan_', '').split('_'); const siteName = parts[0]; const panelName = parts.slice(1).join('_'); adminState[chatId] = `WAITING_FOR_RANGE_DATA_${siteName}_${panelName}`; bot.sendMessage(chatId, `<b>SELECTED PANEL: ${panelName.toUpperCase()}\n\nSEND RANGE DATA:\nFormat: CountryShortName, RangeID, CountryDisplayName (Optional)\n\nExample: BD, 1234, Bangladesh</b>`, { parse_mode: 'HTML' }); }

    if (data === 'get_number_main') sendSiteSelection(chatId, msgId);
    if (data.startsWith('sel_site_')) {
        const siteName = data.split('_')[2]; const ranges = await Range.find({ siteName }); if (ranges.length === 0) return bot.answerCallbackQuery(query.id, { text: "No countries for this site.", show_alert: true });
        let buttons = []; const flags = loadFlags();
        for (let r of ranges) {
            if (r.panel && ['lamix', 'ivasms'].includes(r.panel.toLowerCase())) { const stock = await BulkNumber.countDocuments({ siteName: siteName, countryShortName: r.countryShortName, status: 'available' }); if (stock === 0) continue; }
            const flag = flags.find(f => f.countryShortName === r.countryShortName); let btnText = r.countryDisplayName ? r.countryDisplayName.toUpperCase() : ((flag && flag.countryFullName) ? flag.countryFullName.toUpperCase() : (r.countryShortName||'').toUpperCase());
            let flagStd = getStandardFlag(r.countryShortName); buttons.push({ text: `${flagStd} ${btnText}`, callback_data: `get_num_${r._id}`, style: "primary", icon_custom_emoji_id: getFlagCustomEmojiId(flag) });
        }
        if (buttons.length === 0) return bot.answerCallbackQuery(query.id, { text: "No numbers available right now.", show_alert: true });
        bot.editMessageText(`<b>${tge(CUSTOM_EMOJIS.UI_ELEMENTS.GLOBE, '🌍')} SELECT A COUNTRY:</b>`, { chat_id: chatId, message_id: msgId, parse_mode: 'HTML', reply_markup: { inline_keyboard: [...buildGrid(buttons, 2), [{ text: '🔙 BACK', callback_data: 'get_number_main', style: "danger", icon_custom_emoji_id: CUSTOM_EMOJIS.INLINE_ACTIONS.BACK }]] } }).catch(()=>{});
    }

    if (data.startsWith('get_num_')) {
        let id = data.replace('get_num_', ''); let range;
        try {
            if (id.startsWith('temp-')) { const tParts = id.split('-'); range = { _id: id, rid: tParts[1], countryShortName: 'AUTO', siteName: tParts[2] || 'AUTO', panel: tParts.slice(3).join('-') || 'Stexsms' }; } 
            else if (id.startsWith('temp_')) { const parts = id.split('_'); range = { _id: id, rid: parts[1], countryShortName: 'AUTO', siteName: parts.slice(2).join('_') || 'AUTO', panel: 'Stexsms' }; } 
            else { range = await Range.findById(id); }
        } catch(e) {}
        if (!range) return bot.answerCallbackQuery(query.id, { text: "Range error. Please select again.", show_alert: true });
        triggerGetNumber(chatId, range, msgId);
    }
    
    if (data.startsWith('change_num_') || data.startsWith('change_all_') || data.startsWith('again_num_')) {
        let isSingleChange = data.startsWith('change_num_'); let isAgain = data.startsWith('again_num_');
        let parts = data.split('_'); let id = isSingleChange ? parts[2] : (isAgain ? data.replace('again_num_', '') : data.replace('change_all_', ''));
        if (!isAgain) { bot.deleteMessage(chatId, msgId).catch(()=>{}); messageNumbersTracker.delete(msgId); }
        if (isSingleChange && parts[3]) {
            const targetNum = parts[3];
            const sessKey = `${msgId}_${targetNum}`;
            if (ivasmsSessions.has(sessKey)) ivasmsSessions.get(sessKey).cancelled = true;
            ivasmsSessions.delete(sessKey);
            clearScheduledTimers(targetNum);
            const meta = rentalMetaMap.get(targetNum);
            rentalMetaMap.delete(targetNum);
            if (meta?.rentalId) {
                const slConf = settings.panels.find(p => p.name.toLowerCase() === 'slvirtualnumber');
                if (slConf?.apiKey) {
                    const slBase = resolveSlBaseUrl(slConf.apiUrl);
                    axios.post(`${slBase}/cancel/${encodeURIComponent(meta.rentalId)}`, {}, { headers: { 'X-API-KEY': slConf.apiKey, 'Accept': 'application/json' }, timeout: 5000 }).catch(()=>{});
                }
            }
        } else if (!isAgain && messageNumbersTracker.has(msgId)) {
            const tr = messageNumbersTracker.get(msgId);
            const slConf = settings.panels.find(p => p.name.toLowerCase() === 'slvirtualnumber');
            const slBase = slConf ? resolveSlBaseUrl(slConf.apiUrl) : '';
            for (let numKey of Object.keys(tr.numStatus || {})) {
                const meta = rentalMetaMap.get(numKey);
                rentalMetaMap.delete(numKey);
                if (meta?.rentalId && slConf?.apiKey) {
                    axios.post(`${slBase}/cancel/${encodeURIComponent(meta.rentalId)}`, {}, { headers: { 'X-API-KEY': slConf.apiKey, 'Accept': 'application/json' }, timeout: 5000 }).catch(()=>{});
                }
            }
        }
        let range;
        try {
            if (id.startsWith('temp-')) { const tParts = id.split('-'); range = { _id: id, rid: tParts[1], countryShortName: 'AUTO', siteName: tParts[2] || 'AUTO', panel: tParts.slice(3).join('-') || 'Stexsms' }; } 
            else if (id.startsWith('temp_')) { const tParts = id.split('_'); range = { _id: id, rid: tParts[1], countryShortName: 'AUTO', siteName: tParts.slice(2).join('_') || 'AUTO', panel: 'Stexsms' }; } 
            else { range = await Range.findById(id); }
        } catch(e) {}
        if (!range) return bot.answerCallbackQuery(query.id, { text: "Range error.", show_alert: true });
        triggerGetNumber(chatId, range, null);
    }
    if (data !== 'dummy_copy') bot.answerCallbackQuery(query.id).catch(()=>{});
});
