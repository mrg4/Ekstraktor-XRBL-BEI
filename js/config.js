(function (global) {
  'use strict';

  const MAX_FILE_SIZE_BYTES = 50 * 1024 * 1024;
  const OUTPUT_FILENAME = 'hasil_ekstraksi.xlsx';

  const SECTOR_PREFIX_REGEX = /^([1-9])(21|22|31|32|51|52)\d{4}$/i;
  const SUPPORTED_SECTOR_PREFIXES = ['1', '2', '3', '4', '5', '6', '7', '8'];

  const SECTOR_NAMES = {
    '1': 'Umum',
    '2': 'Properti',
    '3': 'Infrastruktur / Telko / Energi',
    '4': 'Perbankan',
    '5': 'Perusahaan Efek / Sekuritas',
    '6': 'Asuransi',
    '7': 'KIK / DIRE / DINFRA',
    '8': 'Lembaga Pembiayaan'
  };

  const SECTOR_ROUTING = {
    '1': {
      bs: ['1210000', '1220000'],
      is: ['1311000', '1321000', '1312000', '1322000'],
      cf: ['1510000', '1520000']
    },
    '2': {
      bs: ['2210000', '2220000'],
      is: ['2311000', '2321000', '2312000', '2322000'],
      cf: ['2510000', '2520000']
    },
    '3': {
      bs: ['3210000', '3220000'],
      is: ['3311000', '3321000', '3312000', '3322000'],
      cf: ['3510000', '3520000']
    },
    '4': {
      bs: ['4210000', '4220000'],
      is: ['4312000', '4322000', '4311000', '4321000'],
      cf: ['4510000', '4520000']
    },
    '5': {
      bs: ['5210000', '5220000'],
      is: ['5312000', '5322000', '5311000', '5321000'],
      cf: ['5510000', '5520000']
    },
    '6': {
      bs: ['6210000', '6220000'],
      is: ['6312000', '6322000', '6311000', '6321000'],
      cf: ['6510000', '6520000']
    },
    '7': {
      bs: ['7210000', '7220000'],
      is: ['7311000', '7312000', '7321000', '7322000'],
      cf: ['7510000', '7520000']
    },
    '8': {
      bs: ['8210000', '8220000'],
      is: ['8312000', '8322000', '8311000', '8321000'],
      cf: ['8510000', '8520000']
    }
  };

  const IDENTITY_SHEET_NAMES = [
    '1000000',
    'general information',
    'informasi umum',
    'general info',
    'info umum'
  ];

  const BALANCE_SHEET_NAMES = ['1210000', '1220000', 'posisi keuangan'];
  const INCOME_STATEMENT_NAMES = ['1311000', '1321000', '1312000', 'laba rugi'];

  const TICKER_LABEL_PATTERNS = [
    /^\s*kode\s+entitas\s*$/i,
    /^\s*entity\s+ticker\s+symbol\s*$/i,
    /^\s*kode\s+(?:emiten|saham|perusahaan|efek)\s*$/i,
    /^\s*ticker\s+(?:symbol|code)\s*$/i,
    /^\s*stock\s+(?:code|ticker)\s*$/i
  ];

  const TICKER_INLINE_PATTERN =
    /(?:kode\s+(?:entitas|emiten|saham|perusahaan|efek)|entity\s+ticker\s+symbol|ticker\s+(?:symbol|code)|stock\s+(?:code|ticker))\s*[:\-]\s*([A-Z]{4})\b/i;

  const TICKER_VALUE_PATTERN = /^[A-Z][A-Z0-9]{2,9}$/;

  const COMPANY_NAME_LABEL_PATTERNS = [
    /^\s*nama\s+entitas\s*$/i,
    /^\s*entity\s+name\s*$/i,
    /^\s*nama\s+(?:emiten|perusahaan)\s*$/i,
    /^\s*company\s+name\s*$/i
  ];

  const COMPANY_NAME_PATTERN = /(PT\.?\s+.{3,80}?\s+Tbk\.?)/i;

  const REVENUE_KEY = 'Penjualan dan pendapatan usaha';
  const REVENUE_PY_KEY = 'Penjualan dan pendapatan usaha (PriorYearDuration)';
  const EPS_KEY = 'Laba per saham dasar diatribusikan kepada pemilik entitas induk';
  const SHARES_KEY = 'Jumlah saham beredar';
  const PROFIT_PARENT_KEY = 'Laba (rugi) yang dapat diatribusikan ke entitas induk';
  const OPERATING_PROFIT_KEY = 'Laba (rugi) usaha';
  const GROSS_PROFIT_KEY = 'Jumlah laba bruto';
  const CAPEX_KEY = 'Pembayaran untuk perolehan aset tetap';
  const DIVIDEND_KEY = 'Pembayaran dividen';
  const CASH_KEY = 'Kas dan setara kas';

  const EXCLUDED_FROM_NORM = new Set([EPS_KEY, SHARES_KEY]);

  const STRICT_EXACT_ONLY_KEYS = [
    'Pajak dibayar dimuka lancar',
    'Utang obligasi',
    'Jumlah liabilitas jangka panjang',
    'Pinjaman bank jangka panjang'
  ];

  const NON_ZERO_SKIP_METRICS = ['Aset tetap', 'Persediaan lancar'];
  const ABS_POSITIVE_METRICS = [CAPEX_KEY, DIVIDEND_KEY];
  const MODIFIER_EXCLUDE_REGEX = /uang muka|provisi|cadangan|penyusutan/i;

  const BALANCE_SHEET_MAPPING = {
    'Kas dan setara kas': ['kas dan setara kas', 'kas dan bank', 'kas'],
    'Piutang usaha pihak ketiga': [
      'piutang usaha pihak ketiga',
      'piutang usaha - pihak ketiga',
      'piutang dagang pihak ketiga',
      'piutang nasabah pihak ketiga',
      'pinjaman yang diberikan pihak ketiga',
      'piutang nasabah',
      'kredit yang diberikan pihak ketiga',
      'kredit yang diberikan',
      'piutang pembiayaan pihak ketiga',
      'piutang pembiayaan'
    ],
    'Persediaan lancar': ['persediaan lancar', 'persediaan bersih', 'persediaan'],
    'Jumlah aset lancar': ['jumlah aset lancar', 'total aset lancar'],
    'Aset tetap': ['aset tetap', 'aset tetap neto', 'aktiva tetap'],
    'Aset takberwujud': ['aset takberwujud', 'aset tak berwujud'],
    'Jumlah aset tidak lancar': ['jumlah aset tidak lancar', 'total aset tidak lancar'],
    'Jumlah aset': ['jumlah aset'],
    'Utang usaha pihak ketiga': ['utang usaha pihak ketiga', 'utang dagang pihak ketiga'],
    'Pinjaman bank jangka pendek': [
      'pinjaman bank jangka pendek',
      'utang bank jangka pendek',
      'pinjaman yang diterima pihak ketiga',
      'pinjaman yang diterima'
    ],
    'Bagian lancar atas liabilitas jangka panjang': [
      'bagian lancar atas liabilitas jangka panjang',
      'jumlah liabilitas jangka panjang yang jatuh tempo dalam satu tahun'
    ],
    'Jumlah liabilitas jangka pendek': [
      'jumlah liabilitas jangka pendek',
      'jumlah liabilitas lancar',
      'total liabilitas lancar'
    ],
    'Pinjaman bank jangka panjang': [
      'pinjaman bank jangka panjang',
      'utang bank jangka panjang',
      'liabilitas jangka panjang atas utang bank'
    ],
    'Utang obligasi': [
      'liabilitas jangka panjang atas utang obligasi',
      'utang obligasi jangka panjang',
      'utang obligasi',
      'hutang obligasi'
    ],
    'Jumlah liabilitas jangka panjang': [
      'jumlah liabilitas jangka panjang',
      'total liabilitas jangka panjang',
      'jumlah liabilitas tidak lancar'
    ],
    'Jumlah liabilitas': ['jumlah liabilitas'],
    'Saham treasuri': ['saham treasuri', 'saham perbendaharaan'],
    'Jumlah saldo laba': ['jumlah saldo laba', 'total saldo laba'],
    'Jumlah ekuitas yang diatribusikan kepada pemilik entitas induk': [
      'ekuitas yang dapat diatribusikan kepada pemilik entitas induk',
      'jumlah ekuitas yang diatribusikan kepada pemilik entitas induk'
    ],
    'Kepentingan non-pengendali': ['kepentingan non-pengendali', 'kepentingan minoritas'],
    'Jumlah ekuitas': ['jumlah ekuitas', 'total ekuitas'],
    'Jumlah saham beredar': ['jumlah saham beredar', 'saham beredar']
  };

  const INCOME_STATEMENT_MAPPING = {
    'Penjualan dan pendapatan usaha': [
      'penjualan dan pendapatan usaha',
      'pendapatan usaha',
      'pendapatan neto',
      'penjualan neto',
      'pendapatan bunga'
    ],
    'Beban pokok penjualan dan pendapatan': [
      'beban pokok penjualan dan pendapatan',
      'beban pokok penjualan',
      'beban pokok pendapatan',
      'harga pokok penjualan'
    ],
    'Jumlah laba bruto': ['jumlah laba bruto', 'laba bruto', 'laba kotor'],
    'Beban penjualan': ['beban penjualan', 'biaya penjualan'],
    'Beban umum dan administrasi': [
      'beban umum dan administrasi',
      'beban administrasi',
      'biaya umum dan administrasi'
    ],
    'Laba (rugi) usaha': [
      'laba (rugi) usaha',
      'jumlah laba (rugi) usaha',
      'jumlah laba usaha',
      'jumlah laba operasional',
      'laba usaha',
      'rugi usaha',
      'laba operasi',
      'rugi operasi'
    ],
    'Beban keuangan': [
      'beban keuangan',
      'beban bunga dan keuangan',
      'biaya keuangan',
      'beban bunga'
    ],
    'Keuntungan (kerugian) selisih kurs mata uang asing': [
      'keuntungan (kerugian) selisih kurs mata uang asing',
      'keuntungan (kerugian) selisih kurs',
      'laba selisih kurs mata uang asing',
      'rugi selisih kurs mata uang asing'
    ],
    'Jumlah laba (rugi) sebelum pajak penghasilan': [
      'jumlah laba sebelum pajak penghasilan',
      'laba sebelum pajak penghasilan',
      'laba sebelum pajak',
      'rugi sebelum pajak'
    ],
    'Pendapatan (beban) pajak': [
      'pendapatan (beban) pajak',
      'beban pajak penghasilan',
      'manfaat pajak penghasilan'
    ],
    'Jumlah laba (rugi)': [
      'jumlah laba (rugi)',
      'laba (rugi) tahun berjalan',
      'laba (rugi) periode berjalan',
      'laba tahun berjalan',
      'rugi tahun berjalan',
      'laba periode berjalan',
      'rugi periode berjalan'
    ],
    'Laba (rugi) yang dapat diatribusikan ke entitas induk': [
      'laba (rugi) yang dapat diatribusikan ke entitas induk',
      'laba yang dapat diatribusikan kepada pemilik entitas induk',
      'laba (rugi) yang dapat diatribusikan kepada pemilik entitas induk',
      'rugi yang dapat diatribusikan kepada pemilik entitas induk',
      'laba tahun berjalan yang dapat diatribusikan kepada pemilik entitas induk',
      'laba periode berjalan yang dapat diatribusikan kepada pemilik entitas induk',
      'laba (rugi) tahun berjalan yang dapat diatribusikan kepada pemilik entitas induk',
      'laba (rugi) periode berjalan yang dapat diatribusikan kepada pemilik entitas induk'
    ],
    'Laba per saham dasar diatribusikan kepada pemilik entitas induk': [
      'laba per saham dasar diatribusikan kepada pemilik entitas induk',
      'laba (rugi) per saham dasar dari operasi yang dilanjutkan',
      'laba per saham dasar',
      'rugi per saham dasar',
      'laba per saham'
    ]
  };

  const CASH_FLOW_MAPPING = {
    'Penerimaan kas dari pelanggan': [
      'penerimaan kas dari pelanggan',
      'penerimaan dari pelanggan'
    ],
    'Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas operasi': [
      'jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas operasi',
      'kas bersih dari aktivitas operasi'
    ],
    'Pembayaran untuk perolehan aset tetap': [
      'pembayaran untuk perolehan aset tetap',
      'perolehan aset tetap',
      'pembelian aset tetap'
    ],
    'Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas investasi': [
      'jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas investasi',
      'kas bersih dari aktivitas investasi'
    ],
    'Pembayaran dividen': [
      'pembayaran dividen dari aktivitas pendanaan',
      'pembayaran dividen',
      'dividen dibayar'
    ],
    'Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas pendanaan': [
      'jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas pendanaan',
      'kas bersih dari aktivitas pendanaan'
    ],
    'Jumlah kenaikan (penurunan) bersih kas dan setara kas': [
      'jumlah kenaikan (penurunan) bersih kas dan setara kas',
      'kenaikan bersih kas',
      'penurunan bersih kas'
    ]
  };

  const EPS_CONTINUING_LABELS = [
    'laba (rugi) per saham dasar dari operasi yang dilanjutkan',
    'laba per saham dasar dari operasi yang dilanjutkan',
    'rugi per saham dasar dari operasi yang dilanjutkan',
    'laba (rugi) per saham dasar yang diatribusikan kepada pemilik entitas induk dari operasi yang dilanjutkan',
    'laba per saham dasar yang diatribusikan kepada pemilik entitas induk dari operasi yang dilanjutkan',
    'basic earnings (loss) per share from continuing operations'
  ];

  const EPS_DISCONTINUED_LABELS = [
    'laba (rugi) per saham dasar dari operasi yang dihentikan',
    'laba per saham dasar dari operasi yang dihentikan',
    'rugi per saham dasar dari operasi yang dihentikan',
    'laba (rugi) per saham dasar yang diatribusikan kepada pemilik entitas induk dari operasi yang dihentikan',
    'laba per saham dasar yang diatribusikan kepada pemilik entitas induk dari operasi yang dihentikan',
    'basic earnings (loss) per share from discontinued operations'
  ];

  const DISCONTINUED_OPS_PROFIT_LABELS = [
    'laba (rugi) dari operasi yang dihentikan',
    'laba dari operasi yang dihentikan',
    'rugi dari operasi yang dihentikan',
    'jumlah laba (rugi) dari operasi yang dihentikan'
  ];

  const FINANCIAL_GROUP_NAMES = {
    G1: 'Bank',
    G2: 'Lembaga Pembiayaan',
    G3: 'Perusahaan Efek / Manajer Investasi',
    G4: 'Asuransi',
    G5: 'Perusahaan Holding & Investasi'
  };

  const FINANCIAL_GROUP_RULES = {
    G1: {
      cashFromCf: true,
      receivables: [
        'pinjaman yang diberikan pihak ketiga',
        'kredit yang diberikan pihak ketiga',
        'piutang nasabah',
        'kredit yang diberikan'
      ],
      financeCost: ['beban bunga', 'beban bunga dan keuangan', 'beban keuangan'],
      capexNa: true,
      revenueInterest: [
        'pendapatan bunga',
        'pendapatan bunga dan syariah',
        'jumlah pendapatan bunga',
        'pendapatan bunga bersih'
      ],
      revenueSharia: [
        'pendapatan syariah',
        'pendapatan pengelolaan dana oleh bank sebagai mudharib',
        'pendapatan pengelolaan dana',
        'pendapatan bagi hasil'
      ]
    },
    G2: {
      cashFromCf: true,
      receivables: [
        'piutang pembiayaan konsumen pihak ketiga',
        'piutang pembiayaan pihak ketiga'
      ],
      financeCost: ['beban bunga dan keuangan', 'beban keuangan', 'beban bunga'],
      capexNa: false,
      revenueGroups: [
        ['pendapatan bunga dan keuangan'],
        ['pendapatan dari murabahah dan istishna', 'pendapatan margin murabahah'],
        ['pendapatan dari bagi hasil'],
        ['pendapatan dari pembiayaan konsumen', 'pendapatan pembiayaan konsumen'],
        ['pendapatan dari sewa pembiayaan', 'pendapatan sewa pembiayaan'],
        ['pendapatan administrasi'],
        ['pendapatan dari provisi dan komisi'],
        ['pendapatan dari anjak piutang']
      ]
    },
    G3: {
      cashFromCf: false,
      receivables: ['piutang nasabah pihak ketiga', 'piutang nasabah'],
      financeCost: ['beban bunga dan keuangan', 'beban keuangan', 'beban bunga'],
      capexNa: false,
      revenueGroups: [
        [
          'pendapatan kegiatan perantara perdagangan efek',
          'pendapatan kegiatan perantara pedagang efek',
          'pendapatan komisi'
        ],
        [
          'pendapatan kegiatan penjamin emisi dan penjualan efek',
          'pendapatan kegiatan penjamin emisi',
          'pendapatan penjamin emisi efek'
        ],
        ['pendapatan atas pembiayaan transaksi nasabah'],
        ['pendapatan kegiatan jasa manajer investasi', 'pendapatan jasa manajer investasi'],
        [
          'pendapatan kegiatan jasa penasihat keuangan',
          'pendapatan jasa penasihat keuangan',
          'pendapatan penasihat keuangan'
        ]
      ]
    },
    G4: {
      cashFromCf: false,
      receivables: null,
      financeCost: ['beban bunga dan keuangan', 'beban keuangan', 'beban bunga'],
      capexNa: false,
      cashFromCustomers: ['penerimaan premi asuransi'],
      revenueExact: [
        'pendapatan dari premi asuransi',
        'pendapatan premi bruto',
        'pendapatan premi',
        'pendapatan premi neto',
        'pendapatan asuransi'
      ]
    },
    G5: {
      cashFromCf: true,
      receivables: null,
      financeCost: ['beban bunga', 'beban bunga dan keuangan', 'beban keuangan'],
      capexNa: true,
      revenueGroups: [
        [
          'keuntungan (kerugian) perubahan nilai wajar efek',
          'keuntungan (kerugian) bersih atas investasi',
          'keuntungan bersih atas investasi',
          'kerugian bersih atas investasi'
        ],
        ['pendapatan dividen'],
        ['pendapatan bunga']
      ]
    }
  };

  const FINANCIAL_BANK_BORROWINGS_EXACT = [
    'pinjaman yang diterima pihak ketiga',
    'utang bank',
    'utang bank pihak ketiga',
    'pinjaman yang diterima'
  ];

  const RETAINED_EARNINGS_COMPONENTS = [
    'saldo laba yang telah ditentukan penggunaannya',
    'saldo laba yang belum ditentukan penggunaannya',
    'cadangan umum dan wajib',
    'cadangan khusus'
  ];

  const BOND_EXACT_LABELS = [
    'utang obligasi',
    'hutang obligasi',
    'utang obligasi jangka panjang',
    'liabilitas jangka panjang atas utang obligasi',
    'obligasi konversi'
  ];

  const SUKUK_EXACT_LABELS = [
    'sukuk mudharabah',
    'sukuk ijarah',
    'sukuk wakalah',
    'sukuk musyarakah',
    'utang sukuk',
    'sukuk',
    'liabilitas jangka panjang atas sukuk'
  ];

  const TABARRU_LABELS = [
    "jumlah dana tabarru'",
    "dana tabarru'",
    'jumlah dana tabarru',
    'dana tabarru',
    'akumulasi dana tabarru'
  ];

  const FINANCIAL_REVENUE_TAXONOMY = {
    banking: [
      'pendapatan bunga',
      'pendapatan bunga dan syariah',
      'jumlah pendapatan bunga',
      'pendapatan bunga bersih'
    ],
    sharia: [
      'pendapatan syariah',
      'pendapatan pengelolaan dana oleh bank sebagai mudharib',
      'pendapatan pengelolaan dana',
      'pendapatan bagi hasil'
    ],
    insurance: [
      'pendapatan premi',
      'pendapatan premi neto',
      'pendapatan premi bruto',
      'pendapatan asuransi'
    ],
    insurance_invest: [
      'pendapatan bersih investasi',
      'pendapatan investasi',
      'hasil investasi'
    ],
    multifinance: [
      'pendapatan dari pembiayaan',
      'pendapatan pembiayaan',
      'pendapatan dari pembiayaan konsumen',
      'pendapatan dari sewa pembiayaan',
      'pendapatan dari anjak piutang',
      'pendapatan sewa pembiayaan',
      'pendapatan pembiayaan konsumen',
      'pendapatan margin murabahah'
    ],
    securities: [
      'pendapatan komisi',
      'pendapatan kegiatan perantara pedagang efek',
      'pendapatan kegiatan penjamin emisi',
      'pendapatan kegiatan jasa manajer investasi',
      'pendapatan jasa manajer investasi',
      'pendapatan penjamin emisi efek'
    ]
  };

  const MULTIFINANCE_PREFIXES = [
    'pendapatan dari pembiayaan',
    'pendapatan pembiayaan',
    'pendapatan dari sewa pembiayaan',
    'pendapatan sewa pembiayaan',
    'pendapatan dari anjak piutang',
    'pendapatan margin murabahah'
  ];

  const SECURITIES_GROUPS = [
    ['pendapatan komisi', 'pendapatan kegiatan perantara pedagang efek'],
    ['pendapatan kegiatan penjamin emisi', 'pendapatan penjamin emisi efek'],
    ['pendapatan kegiatan jasa manajer investasi', 'pendapatan jasa manajer investasi']
  ];

  const NON_FINANCIAL_REVENUE_FALLBACK = [
    'pendapatan usaha',
    'pendapatan',
    'penjualan',
    'jumlah pendapatan usaha',
    'jumlah pendapatan',
    'total pendapatan usaha',
    'total pendapatan',
    'pendapatan operasi',
    'pendapatan usaha neto',
    'pendapatan dari kontrak dengan pelanggan'
  ];

  const HOLDING_REVENUE_FALLBACK = [
    'keuntungan (kerugian) perubahan nilai wajar efek',
    'keuntungan (kerugian) bersih atas investasi',
    'keuntungan bersih atas investasi',
    'kerugian bersih atas investasi',
    'pendapatan dividen'
  ];

  const DIRE_REVENUE_TAXONOMY = {
    sewa: ['pendapatan sewa', 'pendapatan sewa bersih'],
    dividen: ['pendapatan dividen'],
    bunga: ['pendapatan bunga']
  };

  const BANKING_CASH_TARGETS = [
    'kas dan setara kas arus kas, akhir periode',
    'kas dan setara kas pada akhir periode',
    'kas dan setara kas pada akhir tahun',
    'kas dan setara kas akhir periode'
  ];

  const BANKING_CAPEX_NET_LABELS = [
    'penerimaan dari penjualan (perolehan) aset tetap',
    'penerimaan dari penjualan aset tetap'
  ];

  const BANKING_NA_METRICS = [
    'Persediaan lancar',
    'Jumlah aset lancar',
    'Jumlah aset tidak lancar',
    'Utang usaha pihak ketiga',
    'Bagian lancar atas liabilitas jangka panjang',
    'Jumlah liabilitas jangka pendek',
    'Jumlah liabilitas jangka panjang',
    'Beban pokok penjualan dan pendapatan',
    'Jumlah laba bruto',
    'Beban penjualan'
  ];

  const BANKING_ZERO_TO_NULL_METRICS = [
    'Beban penjualan',
    'Keuntungan (kerugian) selisih kurs mata uang asing'
  ];

  const BY_NATURE_FUNCTION_METRICS = [
    'Beban penjualan',
    'Beban pokok penjualan dan pendapatan',
    'Jumlah laba bruto',
    'Beban umum dan administrasi',
    'Keuntungan (kerugian) selisih kurs mata uang asing'
  ];

  const BY_NATURE_CITE_KEYWORDS = {
    'Beban penjualan': ['penjualan', 'promosi', 'pemasaran', 'iklan'],
    'Beban umum dan administrasi': ['umum', 'administrasi', 'karyawan']
  };

  const R6_BALANCE_SHEET_METRICS = [
    'Pinjaman bank jangka pendek',
    'Pinjaman bank jangka panjang',
    'Utang obligasi',
    'Saham treasuri'
  ];

  const PREFIX_SUM_RULES = {
    currentLongTermFallback: ['liabilitas jangka panjang yang jatuh tempo dalam satu tahun atas'],
    retainedEarningsFallback: [
      'saldo laba yang telah ditentukan penggunaannya',
      'saldo laba yang belum ditentukan penggunaannya',
      'cadangan umum dan wajib',
      'cadangan khusus'
    ],
    intangibleOverride: ['aset takberwujud selain goodwill', 'goodwill'],
    bondsOverride: [
      'liabilitas jangka panjang atas utang obligasi',
      'liabilitas jangka panjang atas sukuk',
      'obligasi konversi'
    ],
    danaSyirkah: ['jumlah dana syirkah temporer', 'dana syirkah temporer']
  };

  const EQUITY_DIVIDEND_KEYWORDS = [
    'distribusi dividen kas',
    'cash dividend',
    'pembagian dividen'
  ];

  const EQUITY_PARENT_HEADERS = [
    'unappropriated',
    'attributable to parent',
    'belum ditentukan',
    'entitas induk'
  ];

  const EQUITY_NCI_HEADERS = ['non-controlling', 'non-pengendali', 'non pengendali'];

  const DUPLICATE_OVERLAP_KEYS = [
    'Jumlah aset lancar',
    'Jumlah aset tidak lancar',
    'Jumlah liabilitas jangka pendek',
    'Jumlah liabilitas jangka panjang',
    'Jumlah aset',
    'Jumlah liabilitas',
    'Jumlah ekuitas'
  ];

  const BANNED_NA_TERMS = [
    'xbrl',
    'sheet',
    'template',
    'ekstraktor',
    'baris',
    '0,0',
    'by nature',
    'by function',
    'buyback'
  ];

  const METRICS_CONFIG = [
    {
      code: 'A',
      category: 'A. Posisi Keuangan (Neraca)',
      items: [
        { id: 'kas_dan_setara_kas', key: 'Kas dan setara kas', defaultChecked: false },
        { id: 'piutang_usaha_pihak_ketiga', key: 'Piutang usaha pihak ketiga', defaultChecked: false },
        { id: 'persediaan_lancar', key: 'Persediaan lancar', defaultChecked: false },
        { id: 'jumlah_aset_lancar', key: 'Jumlah aset lancar', defaultChecked: false },
        { id: 'aset_tetap', key: 'Aset tetap', defaultChecked: false },
        { id: 'aset_takberwujud', key: 'Aset takberwujud', defaultChecked: false },
        { id: 'jumlah_aset_tidak_lancar', key: 'Jumlah aset tidak lancar', defaultChecked: false },
        { id: 'jumlah_aset', key: 'Jumlah aset', defaultChecked: false },
        { id: 'utang_usaha_pihak_ketiga', key: 'Utang usaha pihak ketiga', defaultChecked: false },
        { id: 'pinjaman_bank_jangka_pendek', key: 'Pinjaman bank jangka pendek', defaultChecked: false },
        { id: 'bagian_lancar_liabilitas_jangka_panjang', key: 'Bagian lancar atas liabilitas jangka panjang', defaultChecked: false },
        { id: 'jumlah_liabilitas_jangka_pendek', key: 'Jumlah liabilitas jangka pendek', defaultChecked: false },
        { id: 'pinjaman_bank_jangka_panjang', key: 'Pinjaman bank jangka panjang', defaultChecked: false },
        { id: 'utang_obligasi', key: 'Utang obligasi', defaultChecked: false },
        { id: 'jumlah_liabilitas_jangka_panjang', key: 'Jumlah liabilitas jangka panjang', defaultChecked: false },
        { id: 'jumlah_liabilitas', key: 'Jumlah liabilitas', defaultChecked: false },
        { id: 'saham_treasuri', key: 'Saham treasuri', defaultChecked: false },
        { id: 'jumlah_saldo_laba', key: 'Jumlah saldo laba', defaultChecked: false },
        { id: 'jumlah_ekuitas_pemilik_entitas_induk', key: 'Jumlah ekuitas yang diatribusikan kepada pemilik entitas induk', defaultChecked: false },
        { id: 'kepentingan_non_pengendali', key: 'Kepentingan non-pengendali', defaultChecked: false },
        { id: 'jumlah_ekuitas', key: 'Jumlah ekuitas', defaultChecked: false },
        { id: 'jumlah_saham_beredar', key: 'Jumlah saham beredar', defaultChecked: false }
      ]
    },
    {
      code: 'B',
      category: 'B. Laba Rugi dan Penghasilan Komprehensif Lain',
      items: [
        { id: 'penjualan_dan_pendapatan_usaha', key: 'Penjualan dan pendapatan usaha', defaultChecked: false },
        { id: 'penjualan_dan_pendapatan_usaha_py', key: 'Penjualan dan pendapatan usaha (PriorYearDuration)', defaultChecked: false },
        { id: 'beban_pokok_penjualan_dan_pendapatan', key: 'Beban pokok penjualan dan pendapatan', defaultChecked: false },
        { id: 'jumlah_laba_bruto', key: 'Jumlah laba bruto', defaultChecked: false },
        { id: 'beban_penjualan', key: 'Beban penjualan', defaultChecked: false },
        { id: 'beban_umum_dan_administrasi', key: 'Beban umum dan administrasi', defaultChecked: false },
        { id: 'laba_rugi_usaha', key: 'Laba (rugi) usaha', defaultChecked: false },
        { id: 'beban_keuangan', key: 'Beban keuangan', defaultChecked: false },
        { id: 'keuntungan_kerugian_selisih_kurs', key: 'Keuntungan (kerugian) selisih kurs mata uang asing', defaultChecked: false },
        { id: 'jumlah_laba_rugi_sebelum_pajak', key: 'Jumlah laba (rugi) sebelum pajak penghasilan', defaultChecked: false },
        { id: 'pendapatan_beban_pajak', key: 'Pendapatan (beban) pajak', defaultChecked: false },
        { id: 'jumlah_laba_rugi', key: 'Jumlah laba (rugi)', defaultChecked: false },
        { id: 'laba_rugi_entitas_induk', key: 'Laba (rugi) yang dapat diatribusikan ke entitas induk', defaultChecked: false },
        { id: 'laba_per_saham_dasar', key: 'Laba per saham dasar diatribusikan kepada pemilik entitas induk', defaultChecked: false }
      ]
    },
    {
      code: 'C',
      category: 'C. Arus Kas',
      items: [
        { id: 'penerimaan_kas_dari_pelanggan', key: 'Penerimaan kas dari pelanggan', defaultChecked: false },
        { id: 'kas_bersih_aktivitas_operasi', key: 'Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas operasi', defaultChecked: false },
        { id: 'pembayaran_perolehan_aset_tetap', key: 'Pembayaran untuk perolehan aset tetap', defaultChecked: false },
        { id: 'kas_bersih_aktivitas_investasi', key: 'Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas investasi', defaultChecked: false },
        { id: 'pembayaran_dividen', key: 'Pembayaran dividen', defaultChecked: false },
        { id: 'kas_bersih_aktivitas_pendanaan', key: 'Jumlah arus kas bersih yang diperoleh dari (digunakan untuk) aktivitas pendanaan', defaultChecked: false },
        { id: 'jumlah_kenaikan_penurunan_kas', key: 'Jumlah kenaikan (penurunan) bersih kas dan setara kas', defaultChecked: false }
      ]
    }
  ];

  const ALL_METRIC_KEYS = METRICS_CONFIG.flatMap((cat) => cat.items.map((item) => item.key));

  const CONFIG = {
    MAX_FILE_SIZE_BYTES,
    OUTPUT_FILENAME,
    SECTOR_PREFIX_REGEX,
    SUPPORTED_SECTOR_PREFIXES,
    SECTOR_NAMES,
    SECTOR_ROUTING,
    IDENTITY_SHEET_NAMES,
    BALANCE_SHEET_NAMES,
    INCOME_STATEMENT_NAMES,
    TICKER_LABEL_PATTERNS,
    TICKER_INLINE_PATTERN,
    TICKER_VALUE_PATTERN,
    COMPANY_NAME_LABEL_PATTERNS,
    COMPANY_NAME_PATTERN,
    REVENUE_KEY,
    REVENUE_PY_KEY,
    EPS_KEY,
    SHARES_KEY,
    PROFIT_PARENT_KEY,
    OPERATING_PROFIT_KEY,
    GROSS_PROFIT_KEY,
    CAPEX_KEY,
    DIVIDEND_KEY,
    CASH_KEY,
    EXCLUDED_FROM_NORM,
    STRICT_EXACT_ONLY_KEYS,
    NON_ZERO_SKIP_METRICS,
    ABS_POSITIVE_METRICS,
    MODIFIER_EXCLUDE_REGEX,
    BALANCE_SHEET_MAPPING,
    INCOME_STATEMENT_MAPPING,
    CASH_FLOW_MAPPING,
    EPS_CONTINUING_LABELS,
    EPS_DISCONTINUED_LABELS,
    DISCONTINUED_OPS_PROFIT_LABELS,
    FINANCIAL_GROUP_NAMES,
    FINANCIAL_GROUP_RULES,
    FINANCIAL_BANK_BORROWINGS_EXACT,
    RETAINED_EARNINGS_COMPONENTS,
    BOND_EXACT_LABELS,
    SUKUK_EXACT_LABELS,
    TABARRU_LABELS,
    FINANCIAL_REVENUE_TAXONOMY,
    MULTIFINANCE_PREFIXES,
    SECURITIES_GROUPS,
    NON_FINANCIAL_REVENUE_FALLBACK,
    HOLDING_REVENUE_FALLBACK,
    DIRE_REVENUE_TAXONOMY,
    BANKING_CASH_TARGETS,
    BANKING_CAPEX_NET_LABELS,
    BANKING_NA_METRICS,
    BANKING_ZERO_TO_NULL_METRICS,
    BY_NATURE_FUNCTION_METRICS,
    BY_NATURE_CITE_KEYWORDS,
    R6_BALANCE_SHEET_METRICS,
    PREFIX_SUM_RULES,
    EQUITY_DIVIDEND_KEYWORDS,
    EQUITY_PARENT_HEADERS,
    EQUITY_NCI_HEADERS,
    DUPLICATE_OVERLAP_KEYS,
    BANNED_NA_TERMS,
    METRICS_CONFIG,
    ALL_METRIC_KEYS
  };

  if (typeof module === 'object' && module.exports) {
    module.exports = CONFIG;
  }
  global.IDXExtractor = global.IDXExtractor || {};
  global.IDXExtractor.Config = CONFIG;
})(typeof window !== 'undefined' ? window : globalThis);
