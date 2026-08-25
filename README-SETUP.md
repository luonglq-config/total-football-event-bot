# Cập nhật bot Total Football

## Các file cần chép vào project

Chép và ghi đè các file sau vào thư mục chứa `package.json`:

- `deploy-commands.js`
- `index.js`
- `rule-engine.js`
- `gacha-engine.js`
- thư mục `rules`
- thư mục `templates/gacha_banner`
- thư mục `data`

Giữ nguyên file `.env` hiện tại. Không gửi `.env` hoặc Discord token cho người khác.

Template config phải nằm đúng vị trí:

```text
templates/store_gift_permanent/template.xlsx
```

Các file Gacha Banner phải nằm đúng vị trí:

```text
templates/gacha_banner/template.xlsx
data/master_pool.xlsx
rules/gacha_banner.logic.json
```

Cài thêm thư viện dùng để giữ nguyên công thức và external link của workbook:

```cmd
npm install jszip
```

## Cập nhật slash command

Dừng bot bằng `Ctrl + C`, sau đó chạy:

```cmd
node deploy-commands.js
```

Kết quả đúng:

```text
Đã cập nhật /ping, /event-create và /gacha-banner!
```

## Khởi động bot

```cmd
node index.js
```

## Dùng trên Discord

Chạy `/event-create` và nhập:

- `template`: Store Gift Permanent
- `start-id`: ID đầu tiên, ví dụ `840016`
- `file`: file 数值 `.xlsx`

Bot sẽ tự nhận diện các header lặp, bỏ dòng tiêu đề/dòng trống, tạo config và gửi file `.xlsx` kết quả.

## Dùng lệnh Gacha Banner

Ví dụ:

```text
/gacha-banner topic:德甲最佳阵容
```

Lệnh này không có `start-id`, không chọn template và không upload file. Bot tự đọc
`data/master_pool.xlsx`, chọn cầu thủ theo rule rồi gửi file Excel mới. Ô `数值表!A2`
được để trống.

Bot không còn khóa riêng Best XI. Nó tự nhận diện các nhóm trong rule:

- Best XI: `德甲最佳阵容`, `英超最佳阵容`, `Bundesliga Best XI`
- Cá nhân/UP: `年度之星登贝莱`, `赛季之星...`, `欧战之星...`, `经典时刻...`
- Theo giải: `德甲联赛心愿定制`, `英超联赛精选`
- 5 giải: `五大联赛心愿定制`, `五大联赛精选`
- Pool tháng: `月度卡池`
- Tên topic mới chưa khớp mẫu: dùng logic `Generic/Mixed Gacha` và bot hiện cảnh báo.

Mỗi lần chỉ cần nhập tên topic. File Bundesliga là khung định dạng Excel, không phải danh
sách topic được phép.

Số lượng từng OVR là mốc mềm: được thấp hơn hoặc vượt mốc tham khảo. Pool thường tối đa
OVR97; Best XI được dùng OVR98-99, mỗi OVR này ưu tiên khoảng 2-3 cầu thủ. Mọi Best XI
đều phải có đủ 11 người bắt buộc trong rule.

### Giới hạn cần lưu ý

Template hiện chỉ có reward package ID của Bundesliga. Khi tạo giải khác, bot vẫn tạo
danh sách cầu thủ nhưng sẽ cảnh báo rằng ID tại vùng K32:L44 chưa thể tự đổi. Muốn tự
đổi chính xác cần thêm file `卡池进度奖励汇总表.xlsx` vào engine.

## Lưu ý về file mẫu hiện tại

File `Store_Gift_Input.xlsx` đang thiếu `道具ID` ở hai dòng gift đầu. Bot sẽ báo lỗi các dòng này. Hãy điền đủ `道具ID` rồi chạy lại; bot không tự đoán ID.
