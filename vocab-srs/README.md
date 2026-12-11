# Sổ từ vựng: lưu từ từ YouTube, AI giải thích, ôn tập ngắt quãng

Gặp từ hay khi xem video thì dán vào. AI (Claude, ChatGPT hoặc Gemini) giải thích nghĩa, cấu trúc, ví dụ và lỗi hay gặp. App tạo thẻ ôn theo thuật toán **FSRS** (giống Anki bản mới) và gửi **thông báo** lên điện thoại khi tới giờ ôn.

Mỗi cụm từ sinh ra 3 thẻ:

| Thẻ | Mở ra khi nào | Cách ôn |
|---|---|---|
| Nhớ nghĩa | ngay | thấy tiếng Anh, tự nhớ lại nghĩa |
| Điền chỗ trống | sau 1 ngày | gõ phần còn thiếu trong một câu mới |
| Dịch sang Anh | sau 3 ngày | dịch một câu tiếng Việt, AI chấm và chỉ ra lỗi |

## Link quản lý

- App: https://www.bookquiz.org
- Supabase (database): https://supabase.com/dashboard/project/qziguvdffshxqxkqpgla
- Cloudflare DNS (domain bookquiz.org): https://dash.cloudflare.com/308a05da65c333366b2a49a6ddf1e4da/bookquiz.org/dns/records
- Vercel (deploy, biến môi trường): https://vercel.com/thuyduongbkas-projects/oxford-vocabulary-extractor

## Chạy thử trên máy

```bash
cd vocab-srs
npm install
npm run dev        # mở http://localhost:3000
```

Khi chạy trên máy mà chưa cấu hình gì, dữ liệu lưu ở `.data/db-v2.json`. Tạo tài khoản, rồi vào **Cài đặt** chọn AI và dán API key là dùng được.

## Nhiều người dùng

- Ai có link cũng tự **tạo tài khoản** bằng email và mật khẩu. Mỗi người có sổ từ, lịch ôn, giờ nhắc và thông báo riêng.
- Mỗi người **tự dán API key AI** của mình trong Cài đặt. Key không dùng chung.
- **Một cụm từ chỉ được phân tích và lưu một lần.** Người sau thêm đúng cụm đó thì thấy phân tích ngay, không tốn lượt AI. Sổ của họ chỉ trỏ tới bản phân tích chung, kèm câu gốc và link video riêng của họ.
- **Chia sẻ từ:** mở một từ rồi bấm **↗ Chia sẻ**. Người nhận mở link và bấm **+ Thêm vào sổ**, bản phân tích không bị lưu lại lần nữa.
- Khi không còn ai giữ một cụm từ trong sổ, bản phân tích của nó tự bị xoá.

### Nâng cấp database cũ (bản 1 người dùng) lên nhiều người dùng
1. Vào Supabase **SQL Editor**, chạy file [`supabase/migrate-multiuser.sql`](supabase/migrate-multiuser.sql). App cũ vẫn chạy bình thường sau bước này.
2. Deploy bản mới, mở app và **tạo tài khoản** cho bạn.
3. Vào **Cài đặt → Nhận dữ liệu cũ**, nhập mật khẩu cũ (`APP_PASSWORD`) để gắn toàn bộ từ, lịch ôn và cài đặt cũ vào tài khoản đó. Cách khác: chạy `select claim_legacy_data('email-cua-ban@...');` trong SQL Editor.
4. Nhận xong thì xoá biến `APP_PASSWORD` trên Vercel (chỉ còn dùng cho bước 3).

## Đưa lên mạng để dùng trên điện thoại (miễn phí)

### 1. Supabase (cơ sở dữ liệu)
1. Tạo project tại https://supabase.com.
2. Vào **SQL Editor → New query**, dán nội dung file [`supabase/schema.sql`](supabase/schema.sql) rồi bấm **Run**.
3. Lấy **Project URL** (Project Settings → Data API) và **Secret key** `sb_secret_…` (Project Settings → API Keys).

### 2. Khoá cho thông báo đẩy (chạy 1 lần)
```bash
npx web-push generate-vapid-keys
```

### 3. Vercel
1. Đẩy repo lên GitHub, vào https://vercel.com, chọn **Add New → Project** rồi chọn repo.
2. Đặt **Root Directory** là `vocab-srs`.
3. Thêm các biến môi trường (xem [`.env.example`](.env.example)):

| Biến | Giá trị |
|---|---|
| `SUPABASE_URL` | Project URL |
| `SUPABASE_SERVICE_ROLE_KEY` | Secret key `sb_secret_…` |
| `NEXT_PUBLIC_VAPID_PUBLIC_KEY` | Public Key ở bước 2 |
| `VAPID_PRIVATE_KEY` | Private Key ở bước 2 |
| `VAPID_SUBJECT` | `mailto:email-cua-ban@...` |
| `CRON_SECRET` | một chuỗi ngẫu nhiên dài |

4. Bấm **Deploy**. Mỗi người tự dán API key AI trong trang Cài đặt của app.

### 4. Cài lên điện thoại và bật thông báo
- **Android (Chrome):** mở link app, chọn menu ⋮ → **Thêm vào màn hình chính**.
- **iPhone (Safari, iOS 16.4 trở lên):** bấm **Chia sẻ → Thêm vào MH chính**, rồi **mở app từ màn hình chính** (iPhone chỉ cho bật thông báo khi mở theo cách này).
- Vào **Cài đặt → Bật thông báo trên thiết bị này**, bấm **Gửi thử** để kiểm tra. Máy tính cũng bật được như vậy.

### 5. Giờ nhắc
- `vercel.json` đã hẹn Vercel Cron chạy mỗi ngày lúc **8h sáng giờ Việt Nam** (01:05 UTC). Gói miễn phí của Vercel chỉ cho chạy 1 lần mỗi ngày.
- Muốn nhắc nhiều giờ (ví dụ 8h và 20h, chọn trong Cài đặt): tạo một job miễn phí ở https://cron-job.org, chạy **mỗi giờ** và gọi
  `https://<app-cua-ban>.vercel.app/api/cron/notify?key=<CRON_SECRET>`.
  App chỉ gửi thông báo vào những giờ bạn đã chọn và khi có thẻ cần ôn.

## Chọn AI

| | Model gợi ý | Ghi chú |
|---|---|---|
| Claude | `claude-opus-5-5` (chất lượng tốt nhất), `claude-haiku-5-5` (rẻ, nhanh) | key ở console.anthropic.com |
| Gemini | `gemini-3.5-flash` | có gói miễn phí, key ở aistudio.google.com |
| ChatGPT | bấm "Kiểm tra key" để xem danh sách | key ở platform.openai.com |

## Cấu trúc code
- `src/lib/llm.ts`: gọi Claude, OpenAI hoặc Gemini, prompt phân tích và chấm câu
- `src/lib/srs.ts`: lập lịch ôn bằng FSRS (thư viện `ts-fsrs`)
- `src/lib/db.ts`: lưu trữ dùng Supabase, hoặc file JSON khi chạy trên máy
- `src/app/api/*`: các API; `src/app/(app)/*`: các trang
- `public/sw.js`: service worker nhận và hiển thị thông báo đẩy
