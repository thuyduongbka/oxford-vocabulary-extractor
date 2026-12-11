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

Khi chạy trên máy mà chưa cấu hình gì: không cần mật khẩu, dữ liệu lưu ở `.data/db.json`. Vào **Cài đặt**, chọn AI và dán API key là dùng được.

## Đưa lên mạng để dùng trên điện thoại (miễn phí)

### 1. Supabase (cơ sở dữ liệu)
1. Tạo project tại https://supabase.com.
2. Vào **SQL Editor → New query**, dán nội dung file [`supabase/schema.sql`](supabase/schema.sql) rồi bấm **Run**.
3. Vào **Project Settings → API**, lấy **Project URL** và khoá **service_role**.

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
| `APP_PASSWORD` | mật khẩu để mở app |
| `SUPABASE_URL` | Project URL |
| `SUPABASE_SERVICE_ROLE_KEY` | khoá service_role |
| `NEXT_PUBLIC_VAPID_PUBLIC_KEY` | Public Key ở bước 2 |
| `VAPID_PRIVATE_KEY` | Private Key ở bước 2 |
| `VAPID_SUBJECT` | `mailto:email-cua-ban@...` |
| `CRON_SECRET` | một chuỗi ngẫu nhiên dài |

4. Bấm **Deploy**. API key của AI thì dán trong trang Cài đặt của app, không cần đặt ở đây.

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
