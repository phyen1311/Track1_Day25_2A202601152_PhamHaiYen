# AI Screening Agent — Báo Cáo Tổng Hợp Lab Day 25: AI Product GTM & Monetization Model

**Chương trình:** AI-IN-ACTION — Track 1  
**Học viên:** Phạm Hải Yến  
**Mã học viên:** `2A202601152`  
**Sản phẩm:** AI Screening Agent (Hỗ trợ Tech Recruiter sàng lọc batch CV theo JD)  
**Value Metric:** **HYBRID** (Thuê bao theo gói hạn mức CV đầu vào + Overage/CV)  
**Kênh phân phối (90 ngày):** **PLG** (Product-Led Growth qua self-serve trial 14 ngày/30 CV)  
**Ngày thực hiện:** 27/08/2026  
**File nộp bài kèm theo:**
- [`PhamHaiYen_Day25_model.xlsx`](PhamHaiYen_Day25_model.xlsx): Mô hình tính toán Cost/Job, Pricing Sanity Check, Value Metric, Channel Fit, 90-Day Plan và Benchmarks.
- [`PhamHaiYen_Day25_onepager.docx`](PhamHaiYen_Day25_onepager.docx): Báo cáo tóm tắt điều hành Monetization One-Pager khớp 100% số liệu.

---

## MỤC LỤC

1. [Tổng quan điều hành (Executive Summary) & Bảng số liệu cốt lõi](#1-tổng-quan-điều-hành-executive-summary--bảng-số-liệu-cốt-lõi)
2. [Báo cáo chi tiết 6 Trạm (Stations 1–6)](#2-báo-cáo-chi-tiết-6-trạm-stations-16)
   - [Trạm 1 & 3: Chi phí Cost/Job & Kiểm tra định giá (Pricing Sanity Check)](#trạm-1--3-chi-phí-costjob--kiểm-tra-định-giá-pricing-sanity-check)
   - [Trạm 2: Bảng điểm Value Metric (Attribution & Autonomy)](#trạm-2-bảng-điểm-value-metric-attribution--autonomy)
   - [Trạm 4: Lựa chọn kênh phân phối & Bằng chứng toán học cho PLG](#trạm-4-lựa-chọn-kênh-phân-phối--bằng-chứng-toán-học-cho-plg)
   - [Trạm 5: Pain Moment, Điểm nhúng & Kế hoạch 90 ngày (90-Day Plan)](#trạm-5-pain-moment-điểm-nhúng--kế-hoạch-90-ngày-90-day-plan)
   - [Trạm 6: Evidence Pack & Kết quả bài test người lạ](#trạm-6-evidence-pack--kết-quả-bài-test-người-lạ)
3. [Kiểm soát rủi ro sản phẩm (Risk Checklist & Quality Gates)](#3-kiểm-soát-rủi-ro-sản-phẩm-risk-checklist--quality-gates)
4. [Bằng chứng kỹ thuật & Audit Repo P-164 (Preliminary Development Eval)](#4-bằng-chứng-kỹ-thuật--audit-repo-p-164-preliminary-development-eval)
5. [Nhật ký phản biện tự kiểm bằng AI (Prompt Critique Log §4.7)](#5-nhật-ký-phản-biện-tự-kiểm-bằng-ai-prompt-critique-log-47)
6. [Cấu trúc repository](#6-cấu-trúc-repository)

---

## 1. TỔNG QUAN ĐIỀU HÀNH (EXECUTIVE SUMMARY) & BẢNG SỐ LIỆU CỐT LÕI

Sản phẩm **AI Screening Agent** được thiết kế nhằm giải quyết điểm nghẽn lớn nhất trong quy trình tuyển dụng của các Tech SME: việc sàng lọc thủ công hàng trăm CV mỗi khi mở đợt tuyển dụng. Hệ thống tự động OCR, bóc tách thông tin ứng viên, đối chiếu với Job Description (JD), chấm điểm và sinh giải thích chi tiết có trích dẫn minh chứng để Recruiter ra quyết định duyệt shortlist nhanh chóng.

### Bảng chỉ số tài chính & GTM cốt lõi (Khớp 100% giữa Model và One-Pager)

| Chỉ số / Hạng mục | Giá trị tính toán (USD) | Quy đổi VND (Tỷ giá 26.000) | Nguồn tham chiếu Excel | Đánh giá an toàn |
|---|---:|---:|---|---|
| **Số CV thử nghiệm / tháng** | 150 CV | 150 CV | `1_Cost_Job!B9` | Khối lượng tuyển dụng Tech SME thực tế |
| **Proxy Containment Rate** | 66.7% | 66.7% | `1_Cost_Job!B10` | 240/360 cặp synthetic P-164 (Bảo thủ) |
| **Số CV hoàn thành / tháng** | 100 CV | 100 CV | `1_Cost_Job!B11` | Mẫu số chuẩn hóa cho Cost/Job và Giá |
| **Cost/Job (COGS/CV hoàn thành)** | **$0.0418** | **1,088đ** | `2_Pricing!B5` | Đã gồm LLM, Infra, Retry 8%, QA nội bộ 5% |
| **Giá sàn tối thiểu ($3\times$ Cost/Job)** | **$0.1255** | **3,263đ** | `2_Pricing!B7` | Chuẩn bảo vệ biên lợi nhuận SaaS/AI |
| **Giá bán đề xuất hiệu dụng** | **$0.1731** | **4,500đ** | `2_Pricing!B19` | $4.14\times$ Cost/Job (Vượt sàn $3\times$) |
| **Gross Margin (Biên lợi nhuận gộp)** | **75.8%** | **75.8%** | `2_Pricing!B21` | Nằm trong vùng an toàn $60\% - 80\%$ |
| **Breakeven Containment (@60% GM)** | **40.3%** | **40.3%** | `2_Pricing!B33` | Proxy 66.7% vượt xa điểm hòa vốn 40.3% |
| **Containment khi GM tụt dưới 50%** | **32.2%** | **32.2%** | `2_Pricing!B33` | Ngưỡng rủi ro mô hình |
| **Blended ARPU / tháng** | **$17.31** | **450,000đ** | `4_Channel_Fit!B5` | $90\% \text{ Starter} + 10\% \text{ Pro}$ |
| **ACV (Giá trị hợp đồng năm)** | **$207.69** | **≈ $208 / năm** | `4_Channel_Fit!B10` | Phân khúc SMB / Self-serve |
| **Ngân sách CAC tối đa (Payback 12T)** | **$157.49** | **4,094,826đ** | `4_Channel_Fit!B9` | $\text{ARPU} \times \text{GM} \times 12 \text{ tháng}$ |
| **Số deal / AE / ngày (Sales-Led)** | **9.63 deal** | **9.63 deal/ngày** | `4_Channel_Fit!B16` | **BẤT KHẢ THI về mặt số học ($> 1$)** |
| **CAC thực tế ước tính (Sales-Led)** | **$25,200** | **655,200,000đ** | `4_Channel_Fit!B22` | Cost/Opp $6,300 / Win rate 25% |
| **Độ lệch CAC Sales vs Ngân sách** | **160.0×** | **160.0×** | `4_Channel_Fit!B23` | **KHÔNG KHẢ THI cho Sales $\rightarrow$ Chọn PLG** |

---

## 2. BÁO CÁO CHI TIẾT 6 TRẠM (STATIONS 1–6)

### Trạm 1 & 3: Chi phí Cost/Job & Kiểm tra định giá (Pricing Sanity Check)

#### 1. Định nghĩa Job & Mô hình HITL
- **Định nghĩa Job:** 1 CV được OCR, trích xuất thông tin, đối chiếu với 1 JD, chấm điểm rubric và tạo giải thích kèm trích dẫn để recruiter duyệt. Job chỉ tính là hoàn thành khi pipeline trả đủ output mà không cần đội sản phẩm can thiệp thủ công.
- **Biến thể HITL:** **Biến thể A** — Recruiter phía khách hàng là người duyệt mọi shortlist; các ca không chắc chắn (`INSUFFICIENT_EVIDENCE`) được đẩy về cho recruiter xử lý, không phát sinh chi phí escalation do nhà cung cấp chịu. Tuy nhiên, quy trình vẫn duy trì **5% QA nội bộ** ngẫu nhiên để kiểm soát chất lượng kỹ thuật.

#### 2. Chi tiết cấu thành chi phí Cost/Job (COGS)
- **API LLM (Kịch bản GPT-4o-mini):**
  - Giá API: Input $0.15/1M token, Output $0.60/1M token, Cache Read $0.075/1M token.
  - Mỗi job gồm 2 turns: 1.000 cacheable input tokens, 2.500 fresh input tokens/turn, 400 output tokens/turn.
  - Chi phí LLM sau khi tối ưu Prompt Caching: **$0.001455 / job** (tiết kiệm 4.9% nhờ cache system prompt + JD/rubric).
  - *Quyết định kỹ thuật:* Không sử dụng Batch API vì khách hàng cần kết quả trong 2–5 phút ngay tại Pain Moment của đợt tuyển dụng.
- **Hạ tầng & Dịch vụ phụ trợ (Infra COGS):**
  - OCR: $0.0030 / CV (2 trang × $1.50/1.000 trang).
  - Compute & Cloud Storage: $0.003846 / CV (15.000đ/tháng / 150 CV; embedding chạy local MiniLM không tốn phí API).
  - Logging, Monitoring, Data Compliance: $0.014615 / CV (57.000đ/tháng / 150 CV).
  - Tổng Infra cơ sở: $0.021462 + 8% retry trên OCR/embedding = **$0.021702 / job**.
- **Retry Rate:** Dự phòng **8%** tỷ lệ chạy lại do lỗi mạng hoặc schema validation failure $\rightarrow$ **$0.000116 / job**.
- **QA Nội bộ (HITL):** Lấy mẫu ngẫu nhiên **5%** số CV, thời gian kiểm tra **2 phút/ca**, chi phí nhân sự QA **72.000đ/giờ** ($2.769/giờ) $\rightarrow$ Chi phí QA: **$0.6923 / tháng** (18.000đ/tháng).
- **Tổng COGS hàng tháng:** $3.4909 (biến đổi) + $0.6923 (QA) = **$4.1832 / tháng** (108.764đ).
- **Cost/Job chuẩn hóa trên CV hoàn thành:**
  $$\text{Cost/Job} = \frac{\$4.183248}{100 \text{ completed jobs}} = \mathbf{\$0.041832} \approx \mathbf{1,088\text{đ / CV hoàn thành}}$$

#### 3. Bảng đóng gói Hybrid (Packaging Table — `2_Pricing!A55:G59`)
Mọi mức giá đưa ra trong One-Pager đều được kiểm tra đồng thời với giá sàn $3\times$ (3.263đ) và Gross Margin $\ge 60\%$:

| Gói dịch vụ | Giá niêm yết (đ) | Hạn mức CV đầu vào | Doanh thu / CV đầu vào | Doanh thu / CV hoàn thành (Containment 66.7%) | Gross Margin | Kết luận kiểm tra |
|---|---:|---:|---:|---:|---:|:---:|
| **Starter** | **390.000đ** | 150 CV | 2.600đ | **3.900đ** | **72.1%** | **ĐẠT** ($> 3\times$ và GM $> 60\%$) |
| **Pro** | **990.000đ** | 400 CV | 2.475đ | **3.712,5đ** | **70.7%** | **ĐẠT** ($> 3\times$ và GM $> 60\%$) |
| **Overage** | **2.500đ** | 1 CV | 2.500đ | **3.750đ** | **71.0%** | **ĐẠT** ($> 3\times$ và GM $> 60\%$) |

*Package Mix giả định:* $90\% \text{ Starter} + 10\% \text{ Pro} = 0.9 \times 390.000đ + 0.1 \times 990.000đ = \mathbf{450.000đ/tháng}$ (khớp chính xác với ARPU).

---

### Trạm 2: Bảng điểm Value Metric (Attribution & Autonomy)

#### 1. Chấm điểm Scorecard (`3_Value_Metric`)
- **Attribution Score (4/10):**
  1. Log xử lý gắn với kết quả: 1/2
  2. Eval đo tỷ lệ AI làm đúng độc lập: 0/2 (P-164 hiện là dữ liệu synthetic, chưa có nhãn recruiter thật)
  3. Khách hàng đồng thuận định nghĩa hoàn thành: 0/2 (cần chốt trong pilot)
  4. Phân biệt kết quả AI với yếu tố khác: 1/2
  5. Định nghĩa tính tiền rõ ràng, minh bạch: 2/2
- **Autonomy Score (6/10):**
  1. AI hoàn thành job đầu-cuối: 2/2
  2. Hoạt động ngoài giờ hành chính: 2/2
  3. Tự chuyển tiếp khi độ tin cậy thấp: 1/2
  4. Tỷ lệ can thiệp của người $<20\%$: 0/2 (proxy decisive rate hiện là 66.7%)
  5. Recruiter chỉ kiểm tra mẫu (QA): 1/2
- **Gợi ý từ mô hình:** Vì cả 2 điểm đều $<7/10$, mô hình đề xuất **SEAT hoặc HYBRID**.
- **Quyết định chọn:** **HYBRID** (Phí thuê bao tháng kèm hạn mức CV + tính phí overage theo CV vượt mức). Mô hình này giúp doanh nghiệp dự đoán được ngân sách tuyển dụng cơ bản, đồng thời bảo vệ Gross Margin cho nhà cung cấp khi khối lượng CV tăng đột biến.

#### 2. Benchmark tham chiếu sản phẩm thực tế
- **Workable Agent:** Định giá Hybrid/Usage — \$0.095–\$0.12 cho mỗi candidate evaluation, kết hợp gói Standard từ \$299/tháng ([workable.com/pricing](https://www.workable.com/pricing)).
- **Manatal Professional:** Định giá theo Seat — \$15/user/tháng (trả năm) hoặc \$19/tháng (trả tháng) ([manatal.com](https://www.manatal.com/)).

---

### Trạm 4: Lựa chọn kênh phân phối & Bằng chứng toán học cho PLG

#### 1. Phân tích tính khả thi của Sales-Led Motion
- Với Blended ARPU = 450.000đ/tháng ($17.31), giá trị hợp đồng năm (**ACV**) chỉ đạt **$207.69/năm**.
- Với chỉ tiêu doanh số chuẩn của 1 Account Executive (AE Quota) là $500,000/năm:
  $$\text{Số deal/năm} = \frac{\$500,000}{\$207.69} \approx 2,407.4 \text{ deals/năm} \implies \mathbf{9.63\text{ deals / AE / ngày}}$$
  $\rightarrow$ Việc 1 sales rep chốt gần 10 hợp đồng mới mỗi ngày là **hoàn toàn bất khả thi về mặt vận hành**.
- Chi phí cơ hội bán hàng phân khúc SMB theo báo cáo ICONIQ 2026 là $6,300/opportunity với win rate 25%:
  $$\text{CAC Sales-Led thực tế} = \frac{\$6,300}{25\%} = \mathbf{\$25,200 / khách}$$
  Trong khi ngân sách CAC tối đa cho phép chỉ là **$157.49**. Chi phí sales rep vượt ngân sách **160 lần**.

#### 2. Chấm điểm ma trận lựa chọn kênh (Channel Fit Scorecard)
- **PLG (Product-Led Growth):** **27 / 30 điểm** (Vượt trội về khả năng chi trả, tiếp cận đúng Pain Moment và đo lường nhanh trong 90 ngày).
- **Sales-Led:** 14 / 30 điểm.
- **Partner-Led:** 16 / 30 điểm.
- **Kết luận:** **Chốt DUY NHẤT 1 kênh PLG** cho 90 ngày đầu tiên. Triển khai qua mô hình self-serve trial 14 ngày/30 CV, onboarding tự động và phân phối nội dung organic/inbound qua LinkedIn.

---

### Trạm 5: Pain Moment, Điểm nhúng & Kế hoạch 90 ngày (90-Day Plan)

#### 1. Định vị Pain Moment & Điểm nhúng
- **Thời điểm đau nhất (Mấy giờ?):** 08:30–10:00 sáng ngày làm việc đầu tiên sau khi tin tuyển dụng nhận dồn 50–200 CV mới qua đêm hoặc cuối tuần.
- **Hành động lúc đó:** Tech Recruiter phải mở từng file PDF/CV, so sánh thủ công từng tiêu chí công nghệ với JD, lập bảng tính Excel chấm điểm và soạn danh sách shortlist gửi Hiring Manager trước buổi họp đầu tuần.
- **Kênh đang sử dụng:** LinkedIn Recruiter, TopCV, VietnamWorks hoặc ATS nội bộ; thao tác xuất file hàng loạt dạng PDF hoặc CSV.
- **Điểm nhúng cụ thể (Surface):** **Chrome Extension Side Panel** của AI Screening Agent. Recruiter chỉ cần kéo-thả thư mục PDF/CSV vừa xuất ngay trên tab trình duyệt đang mở mà không cần chuyển sang một website riêng biệt.

#### 2. Kế hoạch hành động 90 ngày (90-Day Plan)

| Giai đoạn | Tháng 1 — HỌC | Tháng 2–3 — ĐÒN BẨY | Tháng 4+ — MỞ RỘNG |
|---|---|---|---|
| **Kênh triển khai** | PLG — Founder-assisted trial | PLG — Self-serve trial + Inbound | PLG — Mở rộng sang ngách kế cận |
| **Mục tiêu khách hàng** | **3 Tech SME · 500 CV** | **10 khách hàng trả phí** | **50 khách hàng trả phí** |
| **Hành động cụ thể** | 1. Tuyển 3 doanh nghiệp pilot và ký DPA/consent<br>2. Chạy benchmark 500 CV, đo containment & override<br>3. Đo time-on-task trước/sau, phỏng vấn sâu recruiter | 1. Mở trial tự phục vụ 14 ngày/30 CV<br>2. Xuất bản template JD chuẩn & case study có số liệu<br>3. Tối ưu UX Chrome Extension và activation rate | 1. Mở rộng sang Software Outsourcing Houses<br>2. Đưa vào thử nghiệm gói Pro 990.000đ/400 CV<br>3. Đánh giá tích hợp API 2 chiều với ATS phổ biến |
| **KPI đo lường** | - Containment $\ge 85\%$<br>- Giảm $\ge 70\%$ thời gian sàng lọc<br>- **0 trường hợp auto-reject** | - Tỷ lệ Trial $\rightarrow$ Paid $\ge 15\%$<br>- CAC thực tế $\le 900.000đ$<br>- Gross Margin $\ge 60\%$ | - Duy trì 50 khách hàng trả phí<br>- Monthly Churn $\le 8\%$<br>- Gross Margin $\ge 60\%$ |
| **Người phụ trách** | **Phạm Hải Yến** | **Phạm Hải Yến** | **Phạm Hải Yến** |

---

### Trạm 6: Evidence Pack & Kết quả bài test người lạ

#### 1. Danh mục tài sản bằng chứng (Evidence Pack)

| Tài sản | Trạng thái | Nội dung chi tiết & Cam kết | Người phụ trách · Deadline |
|---|:---:|---|---|
| **1. Eval Results (Day 21–22)** | **CÓ SƠ BỘ** (Chưa có nhãn recruiter) | Dữ liệu phát triển P-164: 360 cặp synthetic (180 VI/180 EN), 88.3% agreement với suggested heuristic labels; containment proxy 66.7%; 498 regression tests pass. Pilot 500 CV thật sẽ đo accuracy, override rate và subgroup recall. | Phạm Hải Yến · **30/09/2026** |
| **2. Risk Checklist (Day 24)** | **CÓ BẢN SƠ BỘ** (Chờ duyệt pháp lý/pilot) | Hoàn thành ma trận 9 rủi ro: bias/fairness, hallucination/grounding, PII/access, data retention, prompt injection, human oversight. Cần duyệt DPA và chính sách lưu trữ trước pilot. | Phạm Hải Yến · **15/09/2026** |
| **3. Pilot Report** | **CHƯA CÓ** (Pilot chưa diễn ra) | Kế hoạch pilot 4 tuần trên 3 Tech SME với 500 CV thật; đo thời gian tiết kiệm, containment thực tế, tỷ lệ override và báo cáo sự cố. | Phạm Hải Yến · **05/10/2026** |

#### 2. Kết quả Bài Test Người Lạ (Stranger Test)
- **Thời gian đọc:** ~2 phút.
- **Số câu hỏi lại:** **0 câu** (Mục tiêu chuẩn $\le 3$ câu).
- **Kết quả trả lời 3 câu hỏi cốt lõi:**
  1. *Bán gì, cho ai, tính tiền theo đơn vị nào?* $\rightarrow$ **ĐẠT (1b):** AI Screening Agent cho Tech SME / Tech Recruiter; tính phí Hybrid theo gói CV đầu vào và phí overage/CV.
  2. *Có lãi trên mỗi đơn vị không, con số nào chứng minh?* $\rightarrow$ **ĐẠT (2a):** Có lãi vững chắc — Giá hiệu dụng 4.500đ so với Cost/Job 1.088đ/CV hoàn thành; Gross Margin đạt 75.8%.
  3. *Tiếp cận khách qua đâu, vì sao là kênh đó?* $\rightarrow$ **ĐẠT (3c):** PLG qua trial 14 ngày/30 CV và inbound LinkedIn; vì ACV thấp ($208), Sales-Led đòi hỏi 9.63 deal/AE/ngày và CAC vượt ngân sách 160 lần.

---

## 3. KIỂM SOÁT RỦI RO SẢN PHẨM (RISK CHECKLIST & QUALITY GATES)

Phạm vi áp dụng: MVP hỗ trợ recruiter sàng lọc CV; hệ thống **tuyệt đối không tự đưa ra quyết định tuyển dụng hoặc tự động loại ứng viên**.

### Ma trận 9 rủi ro trọng yếu

| Rủi ro | Tác động tiềm ẩn | Kiểm soát bắt buộc (Controls) | Phương pháp kiểm tra / Bằng chứng | Trạng thái hiện tại |
|---|---|---|---|:---:|
| **1. Bias theo tên, giới tính, tuổi, đặc điểm nhạy cảm** | Xếp hạng bất công, rủi ro pháp lý và uy tín | Chỉ chấm điểm theo tiêu chí kỹ năng liên quan JD; che thuộc tính nhạy cảm; không suy diễn khi thiếu dữ liệu | Fairness test suite hoán đổi identity nhưng giữ nguyên hồ sơ năng lực; đo subgroup recall và override | Chưa đo — Gate bắt buộc trước Production |
| **2. Lỗi OCR / Parser bị hiểu nhầm thành "không đạt"** | Loại nhầm ứng viên tiềm năng do sự cố kỹ thuật | Gán trạng thái `INSUFFICIENT_EVIDENCE`; chuyển recruiter duyệt tay; không biến dữ liệu thiếu thành `NOT_MET` | Bộ regression test cho CV định dạng phức tạp/lỗi font; theo dõi extraction error rate | Đã có code control; Cần đo Eval live |
| **3. Hallucination / Trích dẫn sai lệch nội dung CV** | Giải thích sai sự thật, recruiter mất niềm tin | Verifier module kiểm tra grounding; lưu chính xác text span trích dẫn; retry có giới hạn | P-164 có verifier và anti-hallucination fixtures; Pilot đo tỷ lệ grounding error | Đã có code control; Chưa có tỷ lệ live |
| **4. Tự động hóa quá mức (Over-automation)** | Ứng viên bị auto-reject mà không có con người chịu trách nhiệm | Recruiter luôn là người duyệt quyết định cuối; cấm luồng auto-reject; ghi nhận lý do override | KPI pilot: **0 auto-reject**; audit ngẫu nhiên 5% shortlist bởi QA nội bộ | Đã chốt kiến trúc HITL Biến thể A |
| **5. Prompt Injection từ nội dung CV để thao túng điểm** | Điểm số bị can thiệp, rò rỉ system prompt / data | Xem CV/JD là untrusted input; bắt buộc structured output (JSON schema); tách biệt system instructions | Red-team test cases chứa prompt injection trong resume text | Chưa kiểm thử end-to-end |
| **6. Truy cập trái phép hoặc rò rỉ dữ liệu cá nhân (PII)** | Xâm phạm quyền riêng tư ứng viên, vi phạm pháp luật | RBAC theo tenant; mã hóa TLS khi truyền và at-rest; audit log mọi truy cập; không dùng data khách để train model | Security review, audit access-log, ký kết DPA và rà soát vendor API | Thiết kế sơ bộ; Chờ security audit |
| **7. Dữ liệu lưu giữ quá hạn hoặc không thể xóa** | Vi phạm cam kết bảo vệ dữ liệu và quyền ứng viên | Quy định rõ mục đích xử lý; thời hạn retention theo hợp đồng; tính năng export/xóa dữ liệu theo tenant | Kiểm thử tính năng xóa/export dữ liệu; ghi audit log; điều khoản DPA | Cần Legal duyệt chính sách retention |
| **8. Rò rỉ dữ liệu chéo giữa các khách hàng (Cross-tenant)** | Lộ thông tin ứng viên và chiến lược tuyển dụng giữa 2 công ty | Tenant isolation nghiêm ngặt; cache key / embedding index chứa tenant_id; không dùng chung cache giữa các tenant | Bộ kiểm thử Cross-tenant / cross-resume isolation | Đã có cache test; Cần penetration test |
| **9. Model / Prompt drift làm giảm chất lượng đột ngột** | Chi phí biến động, kết quả chấm điểm thiếu ổn định | Semantic versioning cho prompt và model; chạy hồi quy trước khi release; cơ chế rollback tức thì | 498 regression tests hiện pass; chạy bộ Eval có nhãn trước mỗi bản release | Đã có regression test; Chưa có live monitoring |

### 3 Câu trả lời chuẩn mực cho Procurement / IT Doanh nghiệp
1. **Nếu AI chấm sai hoặc có định kiến (bias) thì sao?**  
   $\rightarrow$ Recruiter luôn là người ra quyết định cuối cùng; hệ thống không có tính năng auto-reject, mọi điểm số đều có trích dẫn minh chứng từ CV, duy trì 5% QA nội bộ và pilot đo lường chặt chẽ subgroup recall.
2. **Dữ liệu CV có bị dùng để huấn luyện model và lưu trữ bao lâu?**  
   $\rightarrow$ Mặc định cam kết không sử dụng dữ liệu khách hàng để huấn luyện model khi chưa có văn bản đồng thuận. Thời hạn lưu trữ được quy định cụ thể trong Data Processing Agreement (DPA).
3. **Khi ngừng hợp đồng, dữ liệu có được xuất và xóa hoàn toàn không?**  
   $\rightarrow$ Hệ thống hỗ trợ trích xuất toàn bộ dữ liệu theo tenant và thực hiện quy trình xóa vĩnh viễn trên cơ sở dữ liệu và bản sao lưu kèm biên bản audit log.

### Quality Gates
- **Gate trước khi triển khai Pilot (Dữ liệu thật):** Hoàn tất ký kết DPA/Consent; vượt qua kiểm thử Tenant Isolation và xóa dữ liệu; xác nhận 0 luồng auto-reject; kiểm thử grounding và prompt injection đạt chuẩn.
- **Gate trước khi phát hành Production:** Hoàn tất Eval trên tập holdout có nhãn recruiter thật; hoàn thành security/penetration test; chốt cấu hình model và logging chi phí production; ban hành quy trình ứng phó sự cố (incident response) và rollback.

---

## 4. BẰNG CHỨNG KỸ THUẬT & AUDIT REPO P-164 (PRELIMINARY DEVELOPMENT EVAL)

- **Repository kiểm tra:** `https://github.com/AI20K-Build-Phase-Cohort-3/P-164`
- **Commit hash:** `703955b`
- **Dataset benchmark:** `data/experimental/development_benchmark_v1/match_review_queue.jsonl`
- **Dataset SHA-256 Checksum:** `4566c5c9645b061d5ae31ff978fde376e5b1bac4c0e840bd8319b1fb4cb63127`

### Kết quả đo lường kỹ thuật

| Chỉ số kỹ thuật | Kết quả đo được | Diễn giải đúng bản chất kỹ thuật |
|---|---:|---|
| **Số cặp ứng viên – JD** | 360 cặp | Development benchmark, tập dữ liệu tổng hợp (synthetic data) |
| **Phân bổ ngôn ngữ** | 180 Tiếng Việt / 180 Tiếng Anh | Cân bằng ngôn ngữ theo metadata của dataset |
| **Phân bổ nhãn gợi ý** | 120 likely match / 120 likely not match / 120 uncertain | Nhãn heuristic của bộ tạo dữ liệu, **không phải nhãn của recruiter thật** |
| **Độ đồng thuận 3 lớp (Agreement)** | **318 / 360 = 88.3%** | Mức độ trùng khớp giữa output của rule runner với nhãn heuristic |
| **Decisive Rate (Tỷ lệ phân loại dứt khoát)** | **240 / 360 = 66.7%** | **Dùng làm proxy bảo thủ cho Containment Rate** trong mô hình Cost/Job |
| **Bộ kiểm thử hồi quy (Regression Tests)** | **498 / 498 passed** | Kiểm thử logic mã nguồn trong Python 3.10 (LLM được mock, không phản ánh live latency) |

*Ma trận nhầm lẫn (Confusion Summary):* 120 ca `likely_match` phân loại đúng; 120 ca `likely_not_match` phân loại đúng; 78 ca `uncertain` giữ nguyên trạng thái nghi ngờ và 42 ca `uncertain` được runner phân loại sang `likely_match`.

### Giới hạn bằng chứng (Những điều không được phép tuyên bố sai lệch)
1. **Không gọi 88.3% là "độ chính xác với khách hàng":** Toàn bộ 360 dòng dữ liệu trong benchmark hiện có `label_status = "pending_recruiter_review"` và `recruiter_label = null`.
2. **Không dùng latency 0.01ms của rule runner làm latency sản phẩm:** Rule runner chỉ so khớp chuỗi offline, chưa tính thời gian gọi LLM live.
3. **Không dùng 498 unit test pass làm bằng chứng chất lượng model live:** Các bài test unit dùng mock LLM để kiểm tra luồng code.
4. **Mục tiêu 85% containment:** Chỉ là điều kiện nghiệm thu (pilot gate) trong kế hoạch 90 ngày, không dùng làm kết quả hiện tại.

---

## 5. NHẬT KÝ PHẢN BIỆN TỰ KIỂM BẰNG AI (PROMPT CRITIQUE LOG §4.7)

Nhật ký phản biện tuân thủ nguyên tắc: *AI chỉ đóng vai trò phản biện độc lập; tác giả tự ra quyết định cho từng nhận xét và truy vết thay đổi trực tiếp vào mô hình.*

### 1. Prompt 4.7.1 — Cost/Job Stress Test

| Phản biện của AI | Quyết định | Lý do và điều chỉnh đã thực hiện trong mô hình |
|---|:---:|---|
| **1. Mẫu số tính Cost/Job và Giá bán không thống nhất** (từng dùng số CV đầu vào cho giá nhưng dùng CV hoàn thành cho chi phí) | **ACCEPT** | Thống nhất mẫu số chuẩn hóa là **100 CV hoàn thành** ($= 150 \times 66.7\%$). Cả ô `2_Pricing!B11` và đơn giá hiệu dụng đều dùng chung mẫu số này. |
| **2. Chi phí Retry chỉ tính LLM, bỏ quên OCR và Embedding** | **ACCEPT** | Bổ sung 8% retry rate của chi phí OCR và embedding vào `1_Cost_Job!B41`; ghi chú chi tiết trong comment. |
| **3. Cấu hình Model trong README và repo P-164 không nhất quán** | **ACCEPT** | Repo mặc định Gemini 1.5 Flash nhưng README nhắc GPT-4o-mini. Mô hình chọn kịch bản giá GPT-4o-mini và ghi chú rõ đây là quyết định cấu hình phải chốt trước pilot (`6_Benchmarks!A44:E46`). |
| **4. Chi phí QA 72.000đ/giờ có thể thấp hơn thực tế** | **PARTIAL** | Giữ baseline 72.000đ/giờ để khớp ngân sách QA Day 24 (18.000đ/tháng), đồng thời bổ sung bảng stress test tại 150.000đ/giờ và 250.000đ/giờ trong comment ô `1_Cost_Job!B50`. |
| **5. Đề xuất dùng Batch API để giảm 50% chi phí LLM** | **REJECT** | Từ chối vì Tech Recruiter cần kết quả ngay lập tức trong 2–5 phút tại Pain Moment; việc chờ xử lý batch làm hỏng trải nghiệm người dùng. Ô `1_Cost_Job!B30 = 0` kèm lý do. |
| **6. Containment Rate là biến số rủi ro làm gãy mô hình** | **ACCEPT** | Sử dụng proxy bảo thủ 66.7% thay vì giả định 85%; điểm hòa vốn Gross Margin 60% hiện là 40.3%. Mốc 85% được chuyển thành mục tiêu kiểm chứng trong pilot. |

### 2. Prompt 4.7.5 — One-Pager Defensibility Check

| Phản biện của AI | Quyết định | Lý do và điều chỉnh đã thực hiện trong mô hình |
|---|:---:|---|
| **1. Gói Pro 790.000đ và Overage 1.500đ không đạt giá sàn $3\times$** | **ACCEPT** | Điều chỉnh gói Pro lên **990.000đ / 400 CV** và Overage lên **2.500đ / CV**; đảm bảo cả 3 mức packaging đều vượt giá sàn $3\times$ và đạt Gross Margin $\ge 70\%$. |
| **2. Giá các gói trong One-Pager không liên kết với ô tính Excel** | **ACCEPT** | Bổ sung bảng kiểm tra từng gói Packaging Hybrid tại `2_Pricing!A55:G59`; One-Pager dẫn link trực tiếp về bảng này. |
| **3. "Batch import sau export" chưa phải điểm nhúng cụ thể** | **ACCEPT** | Xác định rõ bề mặt tích hợp là **Chrome Extension Side Panel** nằm ngay trong tab LinkedIn Recruiter / TopCV / ATS. |
| **4. Mức ARPU 450.000đ chưa giải thích rõ từ cơ cấu gói** | **ACCEPT** | Thuyết minh rõ cơ cấu package mix: $90\% \text{ Starter} (390k) + 10\% \text{ Pro} (990k) = 450.000đ$ trong comment `4_Channel_Fit!B5` và One-Pager. |
| **5. Benchmark repo P-164 dễ gây hiểu nhầm là Customer Eval** | **PARTIAL** | Gắn nhãn chuẩn xác là `Preliminary Development Eval` (360 cặp synthetic, chưa có nhãn recruiter thật); chỉ dùng decisive rate 66.7% làm proxy; không tuyên bố 100% binary accuracy. |
| **6. Đề xuất đổi sang Sales-Led vì sản phẩm bán cho doanh nghiệp B2B** | **REJECT** | Từ chối vì ACV chỉ \$208; Sales-Led đòi hỏi 9.63 deal/AE/ngày và CAC sales cao hơn ngân sách 160 lần. **PLG vẫn là kênh duy nhất khả thi về mặt số học**. |

---

## 6. CẤU TRÚC REPOSITORY

```text
Track1_Day25_2A202601152_PhamHaiYen/
├── README.md                           # Báo cáo tổng hợp toàn diện Lab Day 25 (File này)
├── PhamHaiYen_Day25_model.xlsx         # Mô hình tài chính, Cost/Job, Pricing & GTM hoàn chỉnh
└── PhamHaiYen_Day25_onepager.docx      # Tóm tắt điều hành Monetization One-Pager khớp 100% số liệu
```

---
*Báo cáo được hoàn thiện và xác thực tính nhất quán số liệu ngày 27/08/2026 bởi Phạm Hải Yến.*
