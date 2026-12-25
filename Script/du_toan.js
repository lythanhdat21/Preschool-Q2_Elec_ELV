/* Dự toán vật tư (không gồm nhân công), chép từ
 * "Bản gốc/Presup_Tổng hợp báo giá revise 10 (Ký nhận).xlsx". Đơn giá chưa VAT.
 *
 * khop  : mẫu nhận ra mặt hàng này trong sheet "Nhập" (so với Mã hàng + Tên hàng, chữ thường)
 * tuong : mẫu của món tương tự nhưng khác quy cách -> xếp vào "Cần xác nhận"
 * cuon  : 1 cuộn = bao nhiêu mét, khi dự toán tính bằng mét
 * lo    : dự toán ghi "1 lô", không so được số lượng
 * dong  : số dòng trong báo giá được gộp lại (mặc định 1)
 */
/* Bảng "Tổng hợp" của cùng file: vật tư (A) và nhân công (B), chưa VAT */
window.TONG_GOI = [
  { goi: 'Dây điện đèn – quạt', vatTu: 79713600, nhanCong: 185105500 },
  { goi: 'Hệ thống âm thanh PA', vatTu: 105802000, nhanCong: 42000000 },
  { goi: 'Hệ thống Tel-Data', vatTu: 210864000, nhanCong: 56000000 },
  { goi: 'Ổ cắm', vatTu: 38621600, nhanCong: 4780000 },
  { goi: 'Chiếu sáng Façade & Landscape', vatTu: 80777000, nhanCong: 89191500 },
  { goi: 'Cổng kiểm soát ra vào (Swing Barrier)', vatTu: 90000000, nhanCong: 4800000 },
];

window.DU_TOAN = [
  { nhom: 'Đèn – Quạt', hang: [
    { ten: 'Dây điện đơn CV 1.5 mm²', ma: 'Cadivi CV-1.5', dvt: 'm', sl: 3300, gia: 8855, cuon: 100, khop: /(^|[^cv])cv(\/lf)?[ -]*1[.,]5/ },
    { ten: 'Dây điện đơn CV 2.5 mm²', ma: 'Cadivi CV-2.5', dvt: 'm', sl: 667, gia: 13800, cuon: 100, khop: /(^|[^cv])cv(\/lf)?[ -]*2[.,]5/ },
    { ten: 'Cút nối dây nhanh 3 cổng', ma: '', dvt: 'lô', sl: 1, gia: 2000000, lo: true, khop: /cút nối/ },
    { ten: 'Ty ren, tắc kê, kẹp treo ống trên trần', ma: 'VTP-TREO', dvt: 'lô', sl: 1, gia: 25000000, lo: true, khop: /ty ren|tắc kê đạn|cáp treo|lông đền/ },
    { ten: 'Băng keo cách điện, dây thít, nhãn đánh dấu mạch', ma: 'VTP-DQ', dvt: 'lô', sl: 1, gia: 2000000, lo: true, khop: /băng keo|dây rút|dây thít|nhãn in/ },
  ] },
  { nhom: 'Ổ cắm', hang: [
    { ten: 'Hạt ổ cắm đôi 3 chấu 16A', ma: 'Legrand 572633', dvt: 'hạt', sl: 98, gia: 195000, khop: /572633/ },
    { ten: 'Mặt che chữ nhật 3 module', ma: 'Legrand 575011', dvt: 'cái', sl: 98, gia: 92500, khop: /575011/, ghiChu: '37 cái đi kèm 111 nút nhấn (phiếu 14), riêng phần ổ cắm vượt 9' },
    { ten: 'Khung gá nâng đỡ thiết bị 3 module', ma: 'Legrand 576040', dvt: 'cái', sl: 98, gia: 49200, khop: /576040/, ghiChu: '37 cái đi kèm 111 nút nhấn (phiếu 14), riêng phần ổ cắm vượt 9' },
    { ten: 'Hộp ổ cắm bật âm bàn Pop-up 4 module', ma: 'Aluminium/Grey', dvt: 'bộ', sl: 9, gia: 280000, khop: /^(?!.*đế âm).*pop-?up/ },
    { ten: 'Hạt ổ cắm đơn 3 chấu 16A (cho hộp Pop-up)', ma: 'Pearl Grey', dvt: 'hạt', sl: 18, gia: 135000, khop: /ổ cắm đơn/ },
    { ten: 'Đế âm lắp âm bàn cho hộp Pop-up', ma: '', dvt: 'cái', sl: 9, gia: 75000, khop: /đế âm.*(pop-?up|âm bàn)/ },
  ] },
  { nhom: 'Âm thanh PA', hang: [
    { ten: 'Tủ Rack 30U sâu D800 (dùng chung với Tel-Data)', ma: 'Vietrack VR30U-D800', dvt: 'tủ', sl: 1, gia: 8500000, khop: /30u/, tuong: /tủ.*32u/, ghiChu: 'Đã mua tủ 32U-D600. Tủ này có thay tủ 30U-D800 không?' },
    { ten: 'Thiết bị trung tâm All-in-One 240W, 6 vùng', ma: 'TOA VM-3240VA', dvt: 'bộ', sl: 1, gia: 35860000, khop: /vm-?3240/ },
    { ten: 'Micro thông báo chọn vùng', ma: 'TOA RM-200M', dvt: 'bộ', sl: 1, gia: 8450000, khop: /rm-?200/ },
    { ten: 'Bộ phát nhạc nền / nhắc nhở tự động', ma: 'CD/USB/IP', dvt: 'bộ', sl: 1, gia: 4200000, khop: /phát nhạc/ },
    { ten: 'Loa âm trần 6W', ma: 'TOA PC-658R', dvt: 'bộ', sl: 31, gia: 380000, khop: /pc-?658|loa âm trần/ },
    { ten: 'Loa hộp gắn tường chống nước', ma: 'TOA BS-1030W', dvt: 'bộ', sl: 2, gia: 1895000, khop: /bs-?1030|loa hộp|loa kèn/ },
    { ten: 'Cáp âm thanh 2×1.5 mm² chống nhiễu', ma: '425-0051', dvt: 'm', sl: 700, gia: 22500, cuon: 100, khop: /425-?0051|cáp âm thanh|cáp loa/ },
    { ten: 'Vật tư phụ lắp loa (bát loa, ốc vít, tắc kê, dây thít)', ma: 'VTP-PA', dvt: 'lô', sl: 1, gia: 15000000, lo: true, khop: /bát loa|vít|tắ[ct] kê|dây rút|dây thít/ },
  ] },
  { nhom: 'Tel – Data', hang: [
    { ten: 'Router / Firewall trung tâm', ma: 'Ruijie RG-EG210G-P-V3', dvt: 'bộ', sl: 1, gia: 3900000, khop: /eg210|router|firewall/ },
    { ten: 'Switch 11 cổng Gigabit PoE', ma: 'Ruijie RG-ES211GS-P', dvt: 'bộ', sl: 6, gia: 3300000, khop: /es211/ },
    { ten: 'Switch 24 cổng Gigabit PoE+ (chính)', ma: 'Ruijie RG-NBS3100-24GT4SFP-P-V2', dvt: 'bộ', sl: 1, gia: 7800000, khop: /nbs3100/, tuong: /poes?-24370/, ghiChu: 'Đã nhập switch 24 cổng POE(S)-24370C từ Q Gallery. Hàng này cho camera hay thay switch Ruijie?' },
    { ten: 'Bộ lưu điện UPS 2000VA / 1800W', ma: 'APC SRT2000XLI', dvt: 'bộ', sl: 1, gia: 16500000, khop: /srt2000|ups(?![a-z])|lưu điện/ },
    { ten: 'Patch panel 24 cổng Cat6', ma: '19" 1U', dvt: 'bộ', sl: 2, gia: 3250000, khop: /patch panel/ },
    { ten: 'Thanh quản lý cáp ngang 1U', ma: '', dvt: 'cái', sl: 2, gia: 550000, khop: /quản lý cáp/ },
    { ten: 'Dây nhảy Patch Cord Cat6 1.5 m', ma: '', dvt: 'sợi', sl: 60, gia: 45000, khop: /patch cord|dây nhảy.*cat ?6/ },
    { ten: 'Tổng đài IP PBX', ma: 'Grandstream UCM6304A', dvt: 'bộ', sl: 1, gia: 29000000, khop: /ucm6304|tổng đài/ },
    { ten: 'Bộ phát Wi-Fi âm trần', ma: 'Ruijie RAP2200(E)', dvt: 'bộ', sl: 18, gia: 1690000, khop: /^(?!.*(ngoài trời|bảo vệ)).*rap2200/ },
    { ten: 'Bộ phát Wi-Fi phòng bảo vệ + converter', ma: 'Ruijie RAP2200(E)', dvt: 'bộ', sl: 1, gia: 2700000, khop: /rap2200.*(ngoài trời|bảo vệ)/ },
    { ten: 'Ổ cắm mạng đơn (nhân Cat6 + mặt + đế âm)', ma: '', dvt: 'bộ', sl: 32, gia: 240000, khop: /ổ cắm mạng đơn/ },
    { ten: 'Ổ cắm mạng đôi (2 nhân Cat6 + mặt + đế âm)', ma: '', dvt: 'bộ', sl: 12, gia: 380000, khop: /ổ cắm mạng đôi/ },
    { ten: 'Ổ cắm mạng thoại Cat6 (nhân + mặt + đế âm)', ma: '', dvt: 'bộ', sl: 24, gia: 240000, khop: /ổ cắm.*thoại/ },
    { ten: 'Điện thoại bàn IP', ma: 'Grandstream GRP2601P', dvt: 'chiếc', sl: 15, gia: 1380000, khop: /grp2601|điện thoại/ },
    { ten: 'Cáp mạng Cat6 FTP chống nhiễu, cuộn 305 m', ma: 'CommScope 1427254-6', dvt: 'cuộn', sl: 8, gia: 5850000, khop: /1427254|cáp.*cat ?6a?.*(chống nhiễu|ftp)/, ghiChu: 'Cuộn đã mua là Cat6A, dự toán ghi Cat6 FTP' },
    { ten: 'Dây thít, nhãn cáp, tắc kê, băng keo', ma: 'VTP-TD', dvt: 'lô', sl: 1, gia: 500000, lo: true, khop: /dây rút|dây thít|nhãn in|tắ[ct] kê|băng keo/ },
  ] },
  { nhom: 'Đèn Façade', hang: [
    { ten: 'Tủ điện facade lighting (kết nối tủ KNX)', ma: '', dvt: 'cái', sl: 5, gia: 2242500, khop: /tủ điện/, tuong: /cp501[34]/, ghiChu: 'Đã nhập 4 vỏ hộp đấu nối cáp CP5013D/CP5014. Có phải vỏ của tủ điện này không?' },
    { ten: 'CB 2P 40A', ma: 'Panasonic BBD2402CNV', dvt: 'cái', sl: 2, gia: 425500, khop: /bbd2402|^(?!.*(rcbo|chống giật)).*cb 2p 40a/ },
    { ten: 'Contactor iCT 40A 2NO 2P 220V', ma: 'Schneider A9C20842', dvt: 'cái', sl: 2, gia: 1092500, khop: /a9c20842|contactor/ },
    { ten: 'CB chống giật RCBO 2P 40A 30mA', ma: 'Panasonic BBDE24031CNV', dvt: 'cái', sl: 2, gia: 750000, khop: /bbde24031|rcbo|chống giật/ },
    { ten: 'CB 2P 25A', ma: 'Panasonic BBD2252CNV', dvt: 'cái', sl: 3, gia: 224250, khop: /bbd2252|cb 2p 25a/ },
    { ten: 'CB 1P 16A', ma: 'Panasonic BBD1161CNV', dvt: 'cái', sl: 20, gia: 86250, khop: /bbd1161|cb 1p 16a/ },
    { ten: 'Cáp điện 2 lõi CVV-2C×2.5', ma: 'Cadivi CVV-2×2.5', dvt: 'm', sl: 1150, gia: 33925, cuon: 100, khop: /cvv[^0-9]*2c?\s*[x×]\s*2[.,]5/ },
    { ten: 'Cáp điện 3 lõi CVV-3C×2.5', ma: 'Cadivi CVV-3×2.5', dvt: 'm', sl: 200, gia: 44620, cuon: 100, khop: /cvv[^0-9]*3c?\s*[x×]\s*2[.,]5/ },
    { ten: "Keo dán đa năng X'Bond 300 g", ma: "X'traseal X-Bond", dvt: 'chai', sl: 10, gia: 86250, khop: /x['’ -]?bond/ },
    { ten: 'Vật tư phụ (kẹp, vít, tắc kê, đầu cos, băng keo…)', ma: '', dvt: 'lô', sl: 1, gia: 7785500, lo: true, khop: /vít|tắ[ct] kê|đầu cốt|băng keo/ },
  ] },
  { nhom: 'Swing Barrier', hang: [
    { ten: 'Cổng phân làn cánh xoay quang học (2 làn / 3 trụ)', ma: 'Macrosafe MS02B', dvt: 'bộ', sl: 1, gia: 80000000, khop: /ms02b|cổng phân làn|swing/ },
    { ten: 'Tay vịn inox 2 bên hông kèm tấm mica', ma: 'PK-SB01', dvt: 'bộ', sl: 1, gia: 10000000, khop: /tay vịn/ },
  ] },
  { nhom: 'Dùng chung nhiều gói', hang: [
    { ten: 'Ống nhựa cứng PVC D20 (cây 2,9 m)', ma: 'Sino SP9020', dvt: 'cây', sl: 1050, gia: 18400, dong: 4, khop: /ống (điện|nhựa|luồn|pvc|cứng)[^0-9]*20(?!\d)/, ghiChu: 'Gộp Đèn-Quạt 510, PA 80, Tel-Data 160, Façade 300' },
    { ten: 'Ống ruột gà PVC D20', ma: 'Sino SP9020CM', dvt: 'm', sl: 551, gia: 3500, dong: 2, cuon: 50, khop: /ruột gà[^0-9]*20(?!\d)/, ghiChu: 'Gộp Đèn-Quạt 401 m và Façade 3 cuộn; tính 50 m/cuộn' },
    { ten: 'Phụ kiện ống PVC D20 (khớp nối, kẹp, hộp nối)', ma: 'Sino PK-D20', dvt: 'lô', sl: 3, gia: 4000000 / 3, dong: 3, lo: true, khop: /(kẹp|noi|nối|noi rang|ngã \d\/|hộp boch|hộp nối) ?20(?!\d)/ },
  ] },
];
