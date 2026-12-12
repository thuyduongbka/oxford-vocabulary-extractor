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
- cron-job.org (gọi nhắc ôn mỗi 15 phút): https://console.cron-job.org/jobs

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

## Bộ thẻ

- Tab **Từ của tôi → Bộ thẻ**: tạo, đổi tên, xoá bộ. Một từ có thể nằm trong nhiều bộ. Xoá bộ không xoá từ.
- Khi thêm từ, AI gợi ý bộ phù hợp (đánh dấu ✨, tick sẵn). Gợi ý không tốn thêm lượt AI vì đi chung lần phân tích.
- **Ôn theo bộ:** nút **Ôn bộ này** chỉ đưa ra thẻ đến hạn của bộ đó.
- **Chia sẻ bộ:** mở bộ rồi bấm **↗ Chia sẻ**. Người nhận bấm **+ Thêm cả bộ vào sổ của tôi** để có một bộ cùng tên với các từ đó.
- Sổ từ lọc được theo bộ, theo cấp CEFR (B2…) và theo loại từ (idiom, phrasal verb…).

## Đưa lên mạng để dùng trên điện thoại (miễn phí)

### 1. Supabase (cơ sở dữ liệu)
1. Tạo project tại https://supabase.com.
2. Lấy **Project URL** (Project Settings → Data API) và **Secret key** `sb_secret_…` (Project Settings → API Keys).
3. Bấm **Connect** ở đầu trang, chọn **Session pooler** và copy chuỗi kết nối, thay `[YOUR-PASSWORD]` bằng mật khẩu database. Chuỗi này dùng làm `DATABASE_URL`. Không cần tạo bảng bằng tay: bảng được tạo lúc deploy (xem *Thay đổi database*).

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
| `DATABASE_URL` | chuỗi Session pooler ở bước 1 (chỉ cần cho môi trường **Production**) |

4. Bấm **Deploy**. Mỗi người tự dán API key AI trong trang Cài đặt của app.

### 4. Cài lên điện thoại và bật thông báo
- **Android (Chrome):** mở link app, chọn menu ⋮ → **Thêm vào màn hình chính**.
- **iPhone (Safari, iOS 16.4 trở lên):** bấm **Chia sẻ → Thêm vào MH chính**, rồi **mở app từ màn hình chính** (iPhone chỉ cho bật thông báo khi mở theo cách này).
- Vào **Cài đặt → Bật thông báo trên thiết bị này**, bấm **Gửi thử** để kiểm tra. Máy tính cũng bật được như vậy.

### 5. Giờ nhắc
- Mỗi người chọn giờ nhắc trong **Cài đặt**, theo bước 15 phút (ví dụ 08:00, 21:30).
- `vercel.json` hẹn Vercel Cron chạy mỗi ngày lúc **8h sáng giờ Việt Nam** (01:05 UTC). Gói miễn phí của Vercel chỉ cho chạy 1 lần mỗi ngày.
- Để nhắc đúng các giờ đã chọn: tạo một job miễn phí ở https://cron-job.org, lịch `*/15 * * * *` (mỗi 15 phút), gọi
  `https://www.bookquiz.org/api/cron/notify?key=<CRON_SECRET>`.
  Mỗi lần được gọi, app chỉ gửi cho người nào vừa tới giờ nhắc (trong 15 phút gần nhất) và đang có thẻ cần ôn. Mỗi giờ nhắc chỉ gửi 1 lần.
- **Từ vựng định kỳ** (Cài đặt): cứ mỗi 1–12 giờ, trong khung giờ bạn chọn, hiện 1 từ trong sổ (nghĩa + ví dụ) trên thanh thông báo. Thông báo không rung, từ mới thay chỗ từ cũ, giống một widget. Cũng chạy nhờ job cron-job.org ở trên.

## Báo cáo học tập

Trang **Báo cáo** (từ trang chủ, hoặc menu trên máy tính) cho xem theo 7, 30 hoặc 90 ngày: chuỗi ngày học liên tiếp và kỷ lục, số lượt ôn, tỉ lệ nhớ, số từ mới, biểu đồ lượt ôn mỗi ngày, mức độ thuộc của từng từ, tỉ lệ nhớ theo dạng bài (nhận biết, điền từ, tự viết), lịch ôn 7 ngày tới và những từ hay quên nhất.

## Chọn AI

| | Model gợi ý | Ghi chú |
|---|---|---|
| Claude | `claude-opus-5-5` (chất lượng tốt nhất), `claude-haiku-5-5` (rẻ, nhanh) | key ở console.anthropic.com |
| Gemini | `gemini-3.5-flash` | có gói miễn phí, key ở aistudio.google.com |
| ChatGPT | bấm "Kiểm tra key" để xem danh sách | key ở platform.openai.com |
| OpenRouter | `openrouter/free` hoặc model có đuôi `:free` | có model miễn phí, key ở openrouter.ai |
| Groq | `openai/gpt-oss-120b` | có gói miễn phí, rất nhanh, key ở console.groq.com |
| Cerebras | `gpt-oss-120b` | có gói miễn phí, rất nhanh, key ở cloud.cerebras.ai |
| Mistral | `mistral-small-latest` | gói Experiment miễn phí, key ở console.mistral.ai |

Gợi ý dùng miễn phí: đặt key Gemini làm số 1, rồi Groq, Cerebras, OpenRouter làm dự phòng. Gói miễn phí nào cũng giới hạn số lượt, hết lượt thì app tự chuyển sang key tiếp theo.

Trong **Cài đặt → AI phân tích từ** có thể thêm nhiều key (tối đa 10), kể cả nhiều key cùng một loại, mỗi key một model. Thứ tự trong danh sách là thứ tự ưu tiên, đổi bằng nút ↑ ↓. Mỗi lần gọi AI, app thử key số 1 trước. Key đó lỗi vì bất cứ lý do gì (sai key, hết quota, giới hạn tốc độ, quá tải, trả về sai định dạng) thì app thử key tiếp theo. Chỉ khi mọi key đều lỗi mới báo lỗi, kèm lý do của từng key.

## Thay đổi database

Mỗi thay đổi là một file SQL đánh số trong [`supabase/migrations/`](supabase/migrations/), ví dụ `0003_ten_thay_doi.sql`. Không sửa file đã chạy rồi, chỉ thêm file mới.

- Khi deploy **Production**, Vercel chạy `npm run build` = [`scripts/migrate.mjs`](scripts/migrate.mjs) rồi mới build. Script chỉ chạy những file chưa có trong bảng `schema_migrations`, mỗi file trong một transaction.
- Migration lỗi thì deploy dừng, bản cũ vẫn chạy. Sửa file rồi push lại.
- Bản preview không đụng vào database.
- Chạy tay từ máy: đặt `DATABASE_URL` rồi `npm run migrate`.

## Cấu trúc code
- `src/lib/llm.ts`: gọi Claude, Gemini, OpenAI hoặc các dịch vụ cùng chuẩn API OpenAI (OpenRouter, Groq, Cerebras, Mistral), prompt phân tích và chấm câu
- `src/lib/srs.ts`: lập lịch ôn bằng FSRS (thư viện `ts-fsrs`)
- `src/lib/db.ts`: lưu trữ dùng Supabase, hoặc file JSON khi chạy trên máy
- `src/app/api/*`: các API; `src/app/(app)/*`: các trang
- `public/sw.js`: service worker nhận và hiển thị thông báo đẩy
