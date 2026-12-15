"""Hiệu chỉnh có nguồn; không ghi đè file gốc. Tất cả số tiền quy đổi tỷ đồng."""
import csv
CORRECTIONS = [
  [
    "VPB",
    2015,
    "Sheet2!4",
    {
      "Assets": [
        343728,
        193876.428
      ],
      "Equity": [
        163241,
        13388.922
      ],
      "Liabilities": [
        180487,
        180487.506
      ]
    },
    "https://www.vpbank.com.vn/quan-he-nha-dau-tu/bao-cao-tai-chinh/vas/2015/bao-cao-tai-chinh-nam-2015",
    "BCTC hợp nhất 2015: thay vốn bị chép nhầm và tài sản tính từ vốn sai. Đã xử lý từ v20."
  ],
  [
    "MBB",
    2022,
    "Sheet2!198",
    {
      "Provision": [
        1920,
        11975.86
      ]
    },
    "https://webcdn.mbbank.com.vn/public/media/07509ec5-7e3f-4c27-8c95-5fd9c08041a1.pdf",
    "BCTC hợp nhất 2023, thuyết minh 11, tr.45: 1.920 triệu là dự phòng chứng khoán kinh doanh (nguồn nhóm nhập 1.920 tỷ); số dư cho vay đúng là 11.975.860 triệu."
  ],
  [
    "MBB",
    2023,
    "Sheet2!199",
    {
      "Provision": [
        612,
        11469.563
      ]
    },
    "https://webcdn.mbbank.com.vn/public/media/07509ec5-7e3f-4c27-8c95-5fd9c08041a1.pdf",
    "BCTC hợp nhất 2023, thuyết minh 11, tr.45: 612 triệu là dự phòng chứng khoán kinh doanh (nguồn nhóm nhập 612 tỷ); số dư cho vay đúng là 11.469.563 triệu."
  ],
  [
    "VCB",
    2023,
    "Sheet2!166",
    {
      "Liabilities": [
        1395698,
        1674600.532
      ],
      "Deposits": [
        1674601,
        1395697.611
      ]
    },
    "https://cmsv5.fiingroup.vn/medialib/Crawler/2024/2024-04/2024-04-17/20240417_20240417-VCB-Bao-cao-thuong-nien-nam-2023.pdf",
    "BCTC hợp nhất 2023, BCTN tr.150–151: hai khoản nợ phải trả và tiền gửi khách hàng bị đảo."
  ],
  [
    "HDB",
    2014,
    "Sheet2!124",
    {
      "Assets": [
        99525,
        99524.6
      ],
      "Liabilities": [
        90325,
        90325.757
      ],
      "Equity": [
        8874,
        9198.843
      ]
    },
    "https://cdn.hdbank.com.vn/hdbank-file/investor/editor/0QaFqeP3KPcMb65psxVD20190403195136%2F%40%40%40BCTN2015vn_1554296853999.pdf",
    "BCTC hợp nhất 2015, số so sánh 2014: 8.874.049 + 324.794 triệu lợi ích cổ đông không kiểm soát."
  ],
  [
    "HDB",
    2015,
    "Sheet2!125",
    {
      "Assets": [
        106486,
        106485.935
      ],
      "Liabilities": [
        96644,
        96644.256
      ],
      "Equity": [
        9392,
        9841.679
      ]
    },
    "https://cdn.hdbank.com.vn/hdbank-file/investor/editor/0QaFqeP3KPcMb65psxVD20190403195136%2F%40%40%40BCTN2015vn_1554296853999.pdf",
    "BCTC hợp nhất 2015: 9.392.415 + 449.264 triệu lợi ích cổ đông không kiểm soát."
  ],
  [
    "HDB",
    2020,
    "Sheet2!130",
    {
      "Equity": [
        27704,
        24704
      ]
    },
    "https://static2.vietstock.vn/data/HOSE/2020/BCTN/VN/HDB_Baocaothuongnien_2020/BCTN%202020.pdf",
    "BCTN 2020, chỉ tiêu tài chính hợp nhất: vốn chủ sở hữu 24.704 tỷ, không phải 27.704 tỷ. Giữ độ chính xác tỷ đồng của nguồn."
  ],
  [
    "MBB",
    2014,
    "Sheet2!190",
    {
      "Assets": [
        200489,
        200489.173221701
      ],
      "Liabilities": [
        183341,
        183340.962177723
      ],
      "Equity": [
        16561,
        17148.211043978
      ]
    },
    "https://cafef1.mediacdn.vn/Images/Uploaded/DuLieuDownload/2014/MBB_14CN_BCTN.pdf",
    "BCTC hợp nhất 2014: vốn 16.561.084.648.548 VND cộng lợi ích cổ đông thiểu số 587.126.395.430 VND."
  ],
  [
    "STB",
    2014,
    "Sheet2!135",
    {
      "Assets": [
        188678,
        189802.627
      ],
      "Liabilities": [
        171739,
        171739.426
      ],
      "Equity": [
        18063,
        18063.201
      ]
    },
    "https://www.sacombank.com.vn/content/dam/sacombank/cf/nha-dau-tu/bao-cao-thuong-nien/STB_AR2015.pdf",
    "BCTC hợp nhất 2015, số so sánh 2014: tài sản hợp nhất 189.802.627 triệu; giá trị 188.678 tỷ thuộc báo cáo riêng."
  ],
  [
    "STB",
    2015,
    "Sheet2!136",
    {
      "Assets": [
        290364,
        292032.736
      ],
      "Liabilities": [
        269952,
        269952.241
      ],
      "Equity": [
        22080,
        22080.495
      ]
    },
    "https://www.sacombank.com.vn/content/dam/sacombank/cf/nha-dau-tu/bao-cao-thuong-nien/STB_AR2016.pdf",
    "BCTC hợp nhất 2016, số so sánh 2015: tài sản 292.032.736 triệu, thay tài sản báo cáo riêng."
  ],
  [
    "STB",
    2016,
    "Sheet2!137",
    {
      "Assets": [
        329187,
        332023.043
      ],
      "Liabilities": [
        309831,
        309831.109
      ],
      "Equity": [
        22192,
        22191.934
      ]
    },
    "https://www.sacombank.com.vn/content/dam/sacombank/cf/nha-dau-tu/bao-cao-thuong-nien/STB_AR2016.pdf",
    "BCTC hợp nhất 2016: tài sản 332.023.043 triệu, thay tài sản báo cáo riêng."
  ]
]
BY_KEY={(b,y):(cell,fields,url,why) for b,y,cell,fields,url,why in CORRECTIONS}

def apply_verified(d,k):
    if k not in BY_KEY:return
    cell,fields,url,why=BY_KEY[k]
    assert d.get('Finance_Source')==cell,(k,'Vị trí nguồn thay đổi')
    for f,(old,new) in fields.items():
        assert d[f]==old,(k,f,d[f],old)
        d[f]=new
    d['Unit_note'] += '; Hiệu chỉnh có nguồn: '+', '.join(fields)+'; '+why

def audit_rows(data):
    rows=[]
    for b,y,cell,fields,url,why in CORRECTIONS:
        for f,(old,new) in fields.items():
            assert data[(b,y)][f]==new,(b,y,f)
            rows.append([b,y,cell,f,old,new,'Tỷ đồng',why,url])
    for y in range(2013,2021):
        d=data[('SSB',y)]
        assert d['ROA_source'] is None
        rows.append(['SSB',y,d.get('Finance_Source'),'ROA_source',d.get('ROA_original'),None,'Tỷ lệ','ROA gốc bằng LNST/vốn chủ, không phải ROA; chỉ bỏ khỏi độ vững nguồn, giữ ROA tính lại và dữ liệu gốc.','finance.xlsx, Sheet2, P46:P53'])
    return rows

AUDIT_HEADER=['Bank_ID','Year','Vị trí gốc','Chỉ tiêu','Gốc','Sau hiệu chỉnh','Đơn vị','Căn cứ','Nguồn']
