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

export default function handler(req, res) {
  const now = new Date();
  const { y, m } = getVietnamDateParts(now);
  const theme = detectSeasonalTheme(now);

  const bgMap = {
    default: '#fff5f8',
    noel: '#fff8f6',
    tet: '#fff5f5'
  };
  const bg = bgMap[theme] || '#fff5f8';
  const v = `${y}-${m}-${theme}`;

  res.setHeader('Content-Type', 'application/manifest+json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store, max-age=0');
  res.status(200).json({
    name: 'Nhật Ký Tình Yêu • Phát & Vy',
    short_name: 'Nhật Ký Tình Yêu',
    description: 'Góc nhật ký riêng tư lưu giữ ngày yêu nhau, timeline kỷ niệm, album ảnh, góc tâm sự hai chiều và danh sách cùng làm của hai đứa.',
    start_url: './',
    scope: './',
    display: 'standalone',
    orientation: 'portrait-primary',
    background_color: bg,
    theme_color: bg,
    lang: 'vi',
    icons: [
      {
        src: `/favicon/${theme}/android-chrome-192x192.png?v=${v}`,
        sizes: '192x192',
        type: 'image/png',
        purpose: 'any'
      },
      {
        src: `/favicon/${theme}/android-chrome-512x512.png?v=${v}`,
        sizes: '512x512',
        type: 'image/png',
        purpose: 'any maskable'
      }
    ]
  });
}
