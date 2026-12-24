// Nhật Ký Tình Yêu • Widget tự đổi icon/ảnh theo mùa & chính xác Âm lịch (Scriptable iOS)
const BASE_URL = "https://nhat-ky-tinh-yeu.vercel.app";
const LOVE_START = new Date(2023, 10, 3); // 03/11/2023

// Có thể ép test thủ công qua parameter của Widget: "default" | "noel" | "tet"
const forcedTheme = (args.widgetParameter || "").trim().toLowerCase();

// Bảng ngày Mùng 1 Tết Nguyên Đán (Dương lịch, giờ Việt Nam UTC+7)
const TET_DATES = {
  2025: [1, 29],
  2026: [2, 17],
  2027: [2, 6],
  2028: [1, 26],
  2029: [2, 13],
  2030: [2, 3],
  2031: [1, 23],
  2032: [2, 11],
  2033: [1, 31],
  2034: [2, 19],
  2035: [2, 8],
  2036: [1, 28],
  2037: [2, 15],
  2038: [2, 4],
  2039: [1, 24],
  2040: [2, 12]
};

function getVietnamDateParts(now = new Date()) {
  const fmt = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Asia/Ho_Chi_Minh',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit'
  });
  const [y, m, d] = fmt.format(now).split('-').map(Number);
  return { y, m, d };
}

function isTetSeason(now = new Date()) {
  const { y, m, d } = getVietnamDateParts(now);
  const tet = TET_DATES[y];
  if (!tet) return false;

  const todayMs = Date.UTC(y, m - 1, d);
  const tetMs = Date.UTC(y, tet[0] - 1, tet[1]);
  const diffDays = Math.round((todayMs - tetMs) / 86400000);

  // Từ 23 tháng Chạp (7 ngày trước Mùng 1) đến hết Mùng 7 Tết
  return diffDays >= -7 && diffDays <= 7;
}

function detectSeasonalTheme(now = new Date()) {
  const { m, d } = getVietnamDateParts(now);
  if (m === 12 && d >= 10 && d <= 26) return 'noel';
  if (isTetSeason(now)) return 'tet';
  return 'default';
}

function detectTheme(now) {
  if (["default", "noel", "tet"].includes(forcedTheme)) return forcedTheme;
  return detectSeasonalTheme(now);
}

function daysTogether(now) {
  const { y, m, d } = getVietnamDateParts(now);
  const startMs = Date.UTC(LOVE_START.getFullYear(), LOVE_START.getMonth(), LOVE_START.getDate());
  const todayMs = Date.UTC(y, m - 1, d);
  return Math.max(0, Math.floor((todayMs - startMs) / 86400000));
}

async function fetchImageWithFallback(urls) {
  for (const url of urls) {
    try {
      const req = new Request(url);
      req.timeoutInterval = 10;
      const img = await req.loadImage();
      if (img) return img;
    } catch (e) {}
  }
  return null;
}

const now = new Date();
const { y } = getVietnamDateParts(now);
const theme = detectTheme(now);
const v = `${y}-${theme}`;

const imageCandidates = {
  noel: [
    `${BASE_URL}/assets/bg/noel-chibi-pin.png?v=${v}`,
    `${BASE_URL}/favicon/noel/apple-touch-icon.png?v=${v}`,
    `${BASE_URL}/favicon/noel/android-chrome-512x512.png?v=${v}`
  ],
  tet: [
    `${BASE_URL}/assets/bg/tet-chibi-pin.png?v=${v}`,
    `${BASE_URL}/favicon/tet/apple-touch-icon.png?v=${v}`,
    `${BASE_URL}/favicon/tet/android-chrome-512x512.png?v=${v}`
  ],
  default: [
    `${BASE_URL}/apple-touch-icon.png?v=${v}`,
    `${BASE_URL}/favicon/default/apple-touch-icon.png?v=${v}`,
    `${BASE_URL}/icon-512.png?v=${v}`
  ]
};

const palette = {
  default: { bg: "#fff6f9", badge: "#d86591", label: "Yêu nhau" },
  noel:    { bg: "#1b3b2b", badge: "#e63946", label: "Noel" },
  tet:     { bg: "#7f1d1d", badge: "#fbbf24", label: "Tết" }
}[theme];

const widget = new ListWidget();
widget.url = BASE_URL;
widget.setPadding(0, 0, 0, 0);
widget.backgroundColor = new Color(palette.bg);

const img = await fetchImageWithFallback(imageCandidates[theme]);
if (img) {
  widget.backgroundImage = img;
  const grad = new LinearGradient();
  grad.colors = [new Color("#000000", 0), new Color("#000000", 0.55)];
  grad.locations = [0.45, 1];
  widget.backgroundGradient = grad;
}

widget.addSpacer();

const footer = widget.addStack();
footer.layoutHorizontally();
footer.centerAlignContent();
footer.setPadding(6, 10, 8, 10);

const days = daysTogether(now);
const title = footer.addText(`${days} ngày`);
title.font = Font.boldSystemFont(14);
title.textColor = new Color("#ffffff");

footer.addSpacer(4);

const tag = footer.addText(palette.label);
tag.font = Font.mediumSystemFont(10);
tag.textColor = new Color(palette.badge);

widget.refreshAfterDate = new Date(Date.now() + 6 * 60 * 60 * 1000);

if (config.runsInWidget) {
  Script.setWidget(widget);
} else {
  await widget.presentSmall();
}
Script.complete();
