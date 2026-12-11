<div align="center">

![Excel QA — AI2026 Bảng C](docs/assets/banner.svg)

# 📊 Excel QA · AI2026 Bảng C

**Từ câu hỏi tiếng Anh đến đáp án có thể truy về từng ô Excel.**

![Python 3.12+, standard library, OpenRouter, CSV và Docker](docs/assets/badges.svg)

[🚀 Chạy ngay](#chạy-nhanh) · [🧠 Kiến trúc](#kiến-trúc-xử-lý) · [🧪 Kiểm thử](#kiểm-thử-và-đánh-giá) · [🐳 Docker](#chạy-bằng-docker) · [❓ FAQ](#faq)

</div>

---

Hệ thống trả lời câu hỏi tiếng Anh dựa trên dữ liệu trong tệp Excel, phục vụ bài toán Excel Question Answering của AI2026 Bảng C. Chương trình đọc workbook, chuẩn hóa dữ liệu trong bộ nhớ, lập kế hoạch tính toán và xuất đáp án thành CSV.

Hệ thống kết hợp bộ giải Python theo các mẫu đã hỗ trợ với model qua API OpenRouter. Model đề xuất biểu thức có tham chiếu ô; Python thực hiện phép tính, kiểm tra kiểu dữ liệu và định dạng đáp án.

| 📥 Đầu vào | 🧠 Xử lý | 📤 Đầu ra |
|:---:|:---:|:---:|
| Workbook `.xlsx` + câu hỏi `.json` | Python theo mẫu + kế hoạch từ API | Đáp án `.csv` + trace `.json` |

> [!TIP]
> **Muốn xem dữ liệu trước khi cấu hình API?** Chạy `--inspect-only` hoặc `--preprocess-only`. Hai chế độ này không cần key và không gọi model.

<details>
<summary><strong>🧭 Mục lục — mở để xem toàn bộ hướng dẫn</strong></summary>

- [Tính năng](#tính-năng)
- [Cấu trúc thư mục](#cấu-trúc-thư-mục)
- [Yêu cầu môi trường](#yêu-cầu-môi-trường)
- [Chạy nhanh](#chạy-nhanh)
- [Đầu vào và đầu ra](#đầu-vào-và-đầu-ra)
- [Tham số dòng lệnh](#tham-số-dòng-lệnh)
- [Kiến trúc xử lý](#kiến-trúc-xử-lý)
- [Tiền xử lý và kiểm tra dữ liệu](#tiền-xử-lý-và-kiểm-tra-dữ-liệu)
- [Kế hoạch tính toán](#kế-hoạch-tính-toán)
- [Kiểm thử và đánh giá](#kiểm-thử-và-đánh-giá)
- [Chạy bằng Docker](#chạy-bằng-docker)
- [Log và xử lý lỗi](#log-và-xử-lý-lỗi)
- [Đóng gói mã nguồn](#đóng-gói-mã-nguồn)
- [Giới hạn](#giới-hạn)
- [Câu hỏi thường gặp](#faq)
- [Đóng góp và quyền sử dụng](#đóng-góp)

</details>

<a id="tính-năng"></a>

## ✨ Tính năng

- Đọc XLSX bằng thư viện chuẩn Python, không cần Microsoft Excel, pandas hoặc openpyxl.
- Giữ thông tin sheet, địa chỉ ô, vùng gộp, dữ liệu ẩn và giá trị lưu sẵn của công thức.
- Chuẩn hóa văn bản, số và một số biểu diễn ngày; ghi nhận dữ liệu thiếu hoặc mơ hồ.
- Giải một số câu hỏi về tuổi, xếp hạng và bảng thống kê bằng bộ giải cục bộ.
- Gộp các câu hỏi còn lại theo workbook để gửi API, xử lý nhiều workbook đồng thời.
- Cho phép một lượt sửa kế hoạch sau lượt API đầu tiên nếu còn lỗi và thời gian.
- Xuất CSV theo thứ tự câu hỏi, kèm trace tùy chọn để đối chiếu biểu thức và ô nguồn.
- Có chế độ kiểm tra workbook và audit tiền xử lý không gọi API.

### Ba chế độ hoạt động

| Chế độ | Dùng khi | Cần key? | Kết quả |
|---|---|:---:|---|
| 🔍 Inspect | Xem biểu diễn workbook mà bộ giải sử dụng | Không | JSON chứa dữ liệu đã render |
| 🧹 Preprocess | Kiểm tra chuẩn hóa, cảnh báo và cấu trúc bảng | Không | JSON audit và lỗi tải workbook |
| 🧠 Solve | Trả lời câu hỏi và xuất bài giải | Có | CSV đáp án, trace tùy chọn |

<a id="cấu-trúc-thư-mục"></a>

## 🗂️ Cấu trúc thư mục

```text
Excel_QA_AI2026_Bang_C/
├── README.md                    # Hướng dẫn tại thư mục gốc
├── docs/assets/                 # Banner và badge SVG dùng trong README
├── Đề.jpg                       # Ảnh đề được cung cấp
└── Public data 1/
    ├── main.py                  # CLI, điều phối tác vụ, deadline và xuất kết quả
    ├── evaluate.py              # So sánh CSV theo exact match
    ├── benchmark.py             # Chạy nhiều lượt và tổng hợp thời gian, accuracy
    ├── requirements.txt         # Không có dependency Python bên ngoài
    ├── Dockerfile
    ├── .dockerignore
    ├── .gitignore
    ├── README.md                # Tài liệu chi tiết sẵn có trong thư mục ứng dụng
    ├── PREPROCESS_REVIEW.md     # Rà soát tiền xử lý và trường hợp biên
    ├── queries.json             # Câu hỏi công khai
    ├── sample_submission.csv    # Tệp tham chiếu dùng khi đánh giá
    ├── xlsx_files/              # Workbook đầu vào
    ├── solver/
    │   ├── __init__.py
    │   ├── workbook.py          # Đọc XLSX và metadata
    │   ├── preprocess.py        # Chuẩn hóa và chỉ mục cấu trúc
    │   ├── local.py             # Lập kế hoạch theo mẫu
    │   ├── client.py            # Gọi API và đọc kế hoạch JSON
    │   └── engine.py            # Thông dịch biểu thức, định dạng đáp án
    └── tests/
        ├── test_project.py
        └── test_preprocess.py
```

Thư mục `artifacts/` được tạo khi chạy các lệnh bên dưới. Bộ giải không đọc `sample_submission.csv`; tệp này chỉ được công cụ đánh giá và benchmark dùng để so sánh sau khi giải.

<a id="yêu-cầu-môi-trường"></a>

## 🛠️ Yêu cầu môi trường

- Python **3.12 trở lên** theo cấu hình dự án; Docker sử dụng `python:3.12-slim`.
- Chỉ sử dụng thư viện chuẩn Python, không cần cài thêm gói hoặc GPU.
- Khi chạy chế độ giải: cần API key và kết nối tới endpoint được cấu hình.
- Docker chỉ cần thiết nếu muốn chạy ứng dụng trong container.

Kiểm tra phiên bản:

```powershell
python --version
```

Nếu Windows sử dụng Python Launcher, có thể thay `python` trong các lệnh bằng `py -3.12` khi đã cài Python 3.12. Có thể tạo môi trường ảo, nhưng đây không phải bước bắt buộc. `python -m pip install -r requirements.txt` không cài thêm dependency vì tệp chỉ chứa ghi chú.

<a id="chạy-nhanh"></a>

## 🚀 Chạy nhanh

### 1 · Mở thư mục ứng dụng

Các ví dụ dùng PowerShell. Từ thư mục chứa README này, chuyển vào thư mục ứng dụng; **mọi lệnh Python và Docker bên dưới đều chạy tại `Public data 1/`**:

```powershell
Set-Location '.\Public data 1'
```

### 2 · Cấu hình key

Đặt key trong phiên PowerShell hiện tại, thay giá trị minh họa bằng key của bạn:

```powershell
$env:OPENROUTER_API_KEY = 'KEY_CUA_BAN'
```

### 3 · Giải câu hỏi

Chạy bộ câu hỏi công khai:

```powershell
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/submission.csv --trace artifacts/trace.json --workers 10
```

Kiểm tra mã thoát ngay sau lệnh trên:

```powershell
$LASTEXITCODE
```

### 4 · Đánh giá kết quả

Đánh giá và xem kết quả:

```powershell
python evaluate.py --prediction artifacts/submission.csv --reference sample_submission.csv
Get-Content -Encoding UTF8 artifacts/submission.csv
```

Key được truyền qua `--openrouter-key` sẽ được ưu tiên hơn biến môi trường. Biến môi trường chỉ áp dụng trong phiên hiện tại và các tiến trình con. Không ghi key thật vào mã nguồn hoặc tệp chia sẻ. Các câu cần model sẽ gửi câu hỏi và biểu diễn workbook tới API, có thể sử dụng hạn mức và phát sinh chi phí.

<details>
<summary><strong>🐧 Lệnh tương đương trên Linux / macOS</strong></summary>

Từ thư mục gốc của repository:

```bash
cd 'Public data 1'
export OPENROUTER_API_KEY='KEY_CUA_BAN'
python3 main.py \
  --xlsx-dir xlsx_files \
  --queries queries.json \
  --output artifacts/submission.csv \
  --trace artifacts/trace.json \
  --workers 10
```

Kiểm tra mã thoát ngay sau lệnh giải, rồi đánh giá:

```bash
echo $?
python3 evaluate.py --prediction artifacts/submission.csv --reference sample_submission.csv
```

</details>

### Các tệp nhận được

```text
Public data 1/artifacts/
├── submission.csv    ← Mỗi câu hỏi một dòng đáp án
└── trace.json        ← Kế hoạch, ô nguồn và lỗi nếu có
```

> [!IMPORTANT]
> Mã thoát `0` xác nhận chương trình đã tạo đủ đáp án. Dùng công cụ đánh giá để biết các đáp án có khớp tệp tham chiếu hay không.

<a id="đầu-vào-và-đầu-ra"></a>

## 📥 Đầu vào và đầu ra

### Câu hỏi JSON

Tệp UTF-8, chấp nhận BOM, chứa một mảng đối tượng:

```json
[
  {
    "id": "example_q001",
    "file_name": "example.xlsx",
    "query": "What is the total? Answer with only the integer."
  }
]
```

| Trường | Quy tắc |
|---|---|
| `id` | Chuỗi hoặc số nguyên, không rỗng; duy nhất sau khi chuyển thành chuỗi |
| `file_name` | Chuỗi không rỗng, đường dẫn được resolve phải nằm trong `--xlsx-dir` |
| `query` | Chuỗi câu hỏi không rỗng |

Chương trình chỉ tải các workbook được câu hỏi tham chiếu và đọc các sheet của chúng. Ví dụ trên minh họa định dạng, không yêu cầu thay đổi dữ liệu đề.

### CSV đáp án

Tệp UTF-8 gồm đúng hai cột `id,answer`, giữ thứ tự đầu vào:

```csv
id,answer
example_q001,11
example_q002,"40.60, 37.60"
```

Mỗi câu hỏi có một dòng; câu chưa giải được có đáp án trống. Đáp án chỉ chứa kết quả cuối. Thư viện CSV tự đặt dấu ngoặc kép cho đáp án chứa dấu phẩy.

Đường dẫn output phải khác tệp queries và nằm ngoài thư mục Excel. Trace phải khác output, queries và nằm ngoài thư mục Excel. Đầu ra hiện có ở cùng đường dẫn có thể bị ghi đè; dùng tên khác để giữ từng lần chạy.

### Trace JSON

Khi có `--trace`, báo cáo gồm:

- `elapsed_seconds`: thời gian xử lý được ghi nhận trước khi xuất trace.
- `answers`: kế hoạch, danh sách ô nguồn, đáp án và lượt xử lý của từng câu đã giải.
- `errors`: lỗi còn được ghi nhận.
- `missing`: ID chưa có đáp án.

Câu do bộ giải cục bộ xử lý có `provider: "local"` và `attempt: 0`. Trace hỗ trợ truy nguồn và gỡ lỗi; một biểu thức hợp lệ vẫn có thể chọn sai phạm vi hoặc hiểu sai câu hỏi.

<a id="tham-số-dòng-lệnh"></a>

## 🎛️ Tham số dòng lệnh

```powershell
python main.py --help
```

| Tham số | Mặc định | Chức năng |
|---|---|---|
| `--xlsx-dir` | Bắt buộc | Thư mục workbook đầu vào |
| `--queries` | Bắt buộc | Tệp câu hỏi JSON |
| `--output` | Bắt buộc | CSV kết quả, hoặc JSON trong chế độ inspect/audit |
| `--openrouter-key` | `OPENROUTER_API_KEY` | API key khi giải |
| `--openrouter-model` | `qwen/qwen3.7-flash` | Chuỗi model gửi tới API |
| `--openrouter-base-url` | `https://openrouter.ai/api/v1` | URL gốc; client nối thêm `/chat/completions` |
| `--workers` | `10` | Số workbook xử lý đồng thời tối đa, ít nhất 1 |
| `--time-budget` | `110` | Ngân sách xử lý chung, giây, ít nhất 5 |
| `--request-timeout` | `60` | Timeout socket mỗi request, giây, lớn hơn 0 |
| `--trace` | Không ghi | Tệp trace JSON tùy chọn |
| `--inspect-only` | Tắt | Xuất biểu diễn workbook, không gọi API |
| `--preprocess-only` | Tắt | Xuất audit tiền xử lý, không gọi API |

Model và URL trong bảng là giá trị mặc định của mã nguồn, không phải xác nhận về tình trạng phục vụ của dịch vụ. Khi hệ thống chạy truyền model, key hoặc URL khác, chương trình dùng các giá trị được truyền.

Chế độ giải yêu cầu key ngay cả khi bộ giải cục bộ có thể xử lý các câu hỏi. Chạy inspect và audit bằng hai lệnh riêng:

```powershell
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/inspect.json --inspect-only
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/preprocess.json --preprocess-only
```

<a id="kiến-trúc-xử-lý"></a>

## 🧠 Kiến trúc xử lý

```mermaid
flowchart TD
    A[Đọc tham số và câu hỏi] --> B[Đọc XLSX và chuẩn hóa trong bộ nhớ]
    B --> C{Bộ giải cục bộ nhận diện được?}
    C -->|Có| D[Kế hoạch từ Python]
    C -->|Không| E[Gộp theo workbook và gọi API]
    D --> F[Python thông dịch biểu thức và kiểm tra định dạng]
    E --> F
    F --> G{Kế hoạch hợp lệ?}
    G -->|Có| H[Lưu đáp án và ô nguồn]
    G -->|Không, còn lượt và thời gian| I[Gửi lỗi và kế hoạch trước để sửa]
    I --> F
    H --> J[Xuất CSV và trace]
    classDef input fill:#dbeafe,stroke:#2563eb,color:#172554
    classDef local fill:#d1fae5,stroke:#059669,color:#064e3b
    classDef model fill:#ede9fe,stroke:#7c3aed,color:#4c1d95
    classDef decision fill:#fef3c7,stroke:#d97706,color:#78350f
    classDef output fill:#cffafe,stroke:#0891b2,color:#164e63
    class A,B input
    class D,F local
    class E,I model
    class C,G decision
    class H,J output
```

`workbook.py` đọc cấu trúc ZIP/XML của XLSX. `preprocess.py` chuẩn hóa và xây dựng các gợi ý về tiêu đề, nhãn và cấu trúc bảng. `local.py` thử tạo kế hoạch từ các mẫu rõ ràng; trường hợp chưa xử lý được chuyển sang `client.py`.

API trả kế hoạch JSON thay vì tự tính đáp án. `engine.py` phân tích AST và chỉ thực hiện các phép toán, hàm đã cho phép. Bộ giải không thực thi mã Python tùy ý do model trả về. Mỗi workbook có tối đa hai lượt gọi API, gồm lượt đầu và một lượt sửa; việc sửa phụ thuộc thời gian còn lại.

`main.py` điều phối song song theo workbook, giữ các kết quả đã nhận và xuất CSV kể cả khi còn câu thiếu. Ngân sách thời gian là cơ chế điều phối trong ứng dụng; thời gian toàn tiến trình còn có chi phí khởi động và xuất tệp.

<a id="tiền-xử-lý-và-kiểm-tra-dữ-liệu"></a>

## 🧹 Tiền xử lý và kiểm tra dữ liệu

| Dữ liệu | Cách xử lý |
|---|---|
| Unicode, khoảng trắng và nhãn xuống dòng | Chuẩn hóa văn bản, lưu thông tin thay đổi |
| Số dạng chữ | Chuyển khi phù hợp quy tắc số tiếng Anh; giữ trường hợp mơ hồ |
| Mã có số 0 đầu | Giữ dạng chuỗi |
| Phần trăm dạng chữ | `12.5%` được chuẩn hóa thành `12.5`, có ghi nhận |
| Ô định dạng phần trăm | Giữ số gốc, ví dụ `0.125`; không tự đổi thành `12.5` |
| Ngày Excel | Giữ serial và thông tin hệ ngày 1900/1904 |
| Ngày ISO trong ngữ cảnh hỗ trợ | Chuyển về serial Excel |
| Ô gộp, nhãn lặp, tiêu đề nhiều tầng | Giữ tọa độ và tạo gợi ý cấu trúc |
| Ô rỗng, ký hiệu thiếu hoặc lỗi Excel | Không thay bằng số 0; chặn khi được dùng như dữ liệu không hợp lệ |
| Công thức | Dùng cached value nếu có; không tính lại công thức |
| Sheet, hàng và cột ẩn | Giữ dữ liệu và thông tin trạng thái |
| Workbook không tải được | Ghi lỗi, tiếp tục xử lý workbook khác |

Việc chuẩn hóa diễn ra trong bộ nhớ, không ghi lại workbook đầu vào. Chi tiết các trường hợp biên nằm trong [PREPROCESS_REVIEW.md](Public%20data%201/PREPROCESS_REVIEW.md).

<a id="kế-hoạch-tính-toán"></a>

## 🧮 Kế hoạch tính toán

Ví dụ phản hồi model, với workbook minh họa có sheet `Data` và các ô số `B2:B5`:

```json
{
  "plans": [
    {
      "id": "example_q001",
      "sheet": "Data",
      "expression": "SUM(R(\"B2:B5\"))",
      "format": "integer"
    }
  ]
}
```

| Nhóm | Hàm hỗ trợ |
|---|---|
| Đọc dữ liệu | `V`, `R` |
| Tổng hợp | `SUM`, `MEAN`, `MAX`, `MIN`, `ABS`, `ABS_VALUES` |
| Chọn và xếp hạng | `ARGMAX`, `ARGMAX_RANGE`, `RANK`, `AGE_RANK` |
| Danh sách và chuỗi | `ITEM`, `TAKE`, `JOIN` |

Biểu thức hỗ trợ hằng, danh sách, phép `+`, `-`, `*`, `/` và các phép so sánh được triển khai. Kết quả phải tham chiếu dữ liệu workbook; biểu thức chỉ trả một hằng sẽ bị từ chối. `R` đọc cả ô trong phạm vi, vì vậy phạm vi có ô thiếu có thể gây lỗi.

Các định dạng đáp án: `integer`, `decimal2`, `number`, `yes_no`, `text`, `list_integer`, `list_decimal2`. `decimal2` làm tròn theo `ROUND_HALF_UP`; `yes_no` xuất `Yes` hoặc `No`. Chọn đúng sheet, phạm vi, đơn vị và nhóm thống kê vẫn là yêu cầu về ngữ nghĩa của kế hoạch.

### Ví dụ định dạng đáp án

| Format | Giá trị minh họa | Chuỗi xuất ra |
|---|---|---|
| `integer` | `42` | `42` |
| `decimal2` | `40.6` | `40.60` |
| `number` | `12.5` | `12.5` |
| `yes_no` | `True` | `Yes` |
| `text` | `Agriculture` | `Agriculture` |
| `list_integer` | `[12, 18]` | `12, 18` |
| `list_decimal2` | `[40.6, 37.6]` | `40.60, 37.60` |

Các giá trị trên chỉ minh họa cách định dạng, không phải đáp án cho dữ liệu đề.

<a id="kiểm-thử-và-đánh-giá"></a>

## 🧪 Kiểm thử và đánh giá

### Kiểm thử offline

```powershell
python -B -m unittest discover -s tests -v
```

Bộ kiểm thử bao gồm đọc XLSX, chuẩn hóa, dữ liệu thiếu, ngày, định dạng số, bộ giải theo mẫu, thay đổi dữ liệu, API giả lập, sửa kế hoạch và xử lý deadline.

Trong lần rà soát tài liệu này, **19/19 kiểm thử đã đạt trên Python 3.11.9** có sẵn tại máy. Cấu hình runtime của dự án vẫn là Python 3.12 trở lên; kết quả này không thay thế kiểm chứng container Python 3.12 hoặc API thật.

### Đánh giá CSV

```powershell
python evaluate.py --prediction artifacts/submission.csv --reference sample_submission.csv
```

Đánh giá so sánh chuỗi đáp án chính xác theo ID, bao gồm định dạng số, chữ hoa/thường và khoảng trắng. Báo cáo có `correct`, `total`, `exact_match_accuracy`, `extra_ids` và `mismatches`. Công cụ từ chối CSV sai cột hoặc trùng ID, trả mã 1 khi có câu khác đáp án hoặc ID dư.

### Benchmark API thật

Sau khi đặt `OPENROUTER_API_KEY`:

```powershell
python benchmark.py --runs 3 --workers 4 10 --output-dir artifacts/benchmark
```

Lệnh chạy ba lượt cho mỗi cấu hình workers, lưu CSV, trace, log và `summary.json`. Báo cáo tổng hợp median, p95 mẫu và accuracy trung bình. Benchmark có timeout tiến trình con 120 giây; đây là cấu hình công cụ, không phải xác nhận giới hạn của ban tổ chức. Số lượt ít chỉ cung cấp ước lượng p95 sơ bộ.

README trong thư mục ứng dụng có ghi số liệu benchmark trước đây. Bản tài liệu gốc này không coi các số liệu đó là kết quả vừa tái kiểm chứng: lần rà soát này chưa gọi API thật hoặc build/chạy Docker. Accuracy trên bộ công khai không bảo đảm accuracy trên bộ ẩn.

### Đọc báo cáo đánh giá

Ví dụ minh họa khi cả hai câu trong một bộ dữ liệu giả định đều khớp:

```json
{
  "correct": 2,
  "total": 2,
  "exact_match_accuracy": 1.0,
  "extra_ids": [],
  "mismatches": []
}
```

| Chỉ số | Cách đọc |
|---|---|
| `correct / total` | Số đáp án khớp trên số câu tham chiếu |
| `exact_match_accuracy` | Tỷ lệ khớp, từ 0 đến 1 |
| `extra_ids` | ID xuất dư so với tệp tham chiếu |
| `mismatches` | ID cùng đáp án kỳ vọng và đáp án thực tế không khớp |

<a id="chạy-bằng-docker"></a>

## 🐳 Chạy bằng Docker

Thực hiện tại `Public data 1/`, với Docker hỗ trợ Linux containers. Build cho Linux amd64:

```powershell
docker build --platform linux/amd64 -t excel-qa-ai2026 .
```

Chạy với dữ liệu được mount chỉ đọc và thư mục kết quả riêng:

```powershell
New-Item -ItemType Directory -Force artifacts | Out-Null
$taskDataPath = (Get-Location).Path
$taskOutputPath = (Resolve-Path artifacts).Path
docker run --rm --platform linux/amd64 `
  -e OPENROUTER_API_KEY `
  --mount "type=bind,source=$taskDataPath,target=/data,readonly" `
  --mount "type=bind,source=$taskOutputPath,target=/out" `
  excel-qa-ai2026 `
  --xlsx-dir /data/xlsx_files `
  --queries /data/queries.json `
  --output /out/submission.csv `
  --trace /out/trace.json
```

Biến môi trường key phải được đặt trong PowerShell trước khi chạy. Dockerfile chỉ sao chép `main.py` và `solver/`; dữ liệu được cung cấp bằng mount. Có thể thêm các tham số model/base URL/workers sau tên image. Để kiểm tra container không gọi API, thêm `--preprocess-only` và đổi output thành `/out/preprocess.json`.

<a id="log-và-xử-lý-lỗi"></a>

## 🩺 Log và xử lý lỗi

Log là các dòng JSON trên **stderr**, gồm các sự kiện như `request_started`, `request_finished`, `workbook_complete`, `deadline_reached`, `finished` hoặc `fatal`. Kết quả được ghi vào tệp do `--output` chỉ định.

| Mã thoát của `main.py` | Ý nghĩa |
|---|---|
| `0` | Giải đủ câu; hoặc hoàn tất inspect/audit mà không có lỗi tải workbook |
| `1` | Lỗi nghiêm trọng được ghi bằng sự kiện `fatal` |
| `2` | Còn câu thiếu hoặc lỗi tải workbook trong audit/inspect; cũng là mã lỗi tham số của argparse |

Mã 0 của chế độ giải cho biết đã tạo đủ đáp án, chưa chứng minh đáp án đúng. Xem `evaluate.py` để kiểm tra exact match.

| Triệu chứng | Cách xử lý |
|---|---|
| Không tìm thấy `main.py` | Chuyển vào `Public data 1/` |
| Không nhận lệnh `python` | Kiểm tra Python/PATH hoặc sử dụng Python Launcher |
| Thiếu API key | Đặt `OPENROUTER_API_KEY` trong cùng phiên hoặc truyền tham số key |
| API HTTP 401/403 | Kiểm tra key và quyền truy cập |
| API HTTP 402 | Kiểm tra số dư hoặc hạn mức tài khoản |
| API HTTP 429 | Giảm workers và kiểm tra giới hạn request |
| API transport failure | Kiểm tra mạng, proxy và base URL |
| Unknown sheet / Missing cell | Đối chiếu tên sheet, tọa độ và kế hoạch trong trace |
| Unsupported expression | Xem biểu thức model trả và lỗi của lượt sửa |
| Deadline hoặc `missing` không rỗng | Kiểm tra độ trễ API, ngân sách thời gian và lỗi từng câu |
| CSV đủ dòng nhưng accuracy thấp | Kiểm tra phạm vi, đơn vị, nhóm thống kê và định dạng đáp án |
| PermissionError khi ghi kết quả | Đóng tệp đang mở trong Excel và kiểm tra quyền thư mục |
| Tiếng Việt hiển thị sai trong PowerShell | Đọc tệp bằng `Get-Content -Encoding UTF8` |
| Docker không chạy hoặc mount lỗi | Kiểm tra Docker đang hoạt động, Linux containers và đường dẫn mount |

<a id="đóng-gói-mã-nguồn"></a>

## 📦 Đóng gói mã nguồn

Docker build context phải có `Dockerfile`, `main.py` và đầy đủ `solver/*.py`. Nếu cần tạo ZIP để bàn giao, giữ `Dockerfile` ở gốc gói và kèm README hướng dẫn. Có thể thêm công cụ đánh giá và tests khi bên nhận cần tái kiểm chứng.

Không đóng gói key thật, môi trường ảo, cache Python hoặc kết quả benchmark không cần thiết. Giữ dữ liệu đề gốc riêng và đối chiếu tên gói, dung lượng, kiến trúc container cùng các tham số chạy với hướng dẫn chính thức trước khi nộp. Quy trình trên mô tả cách tổ chức mã hiện có, không thay thế quy định cuộc thi.

### Checklist trước khi bàn giao

- [ ] Chạy bộ kiểm thử offline thành công.
- [ ] Giải bộ dữ liệu cần bàn giao và đánh giá CSV.
- [ ] Đọc trace để kiểm tra các câu lỗi hoặc đáp án nghi ngờ.
- [ ] Build và chạy container trên kiến trúc đích nếu nộp Docker.
- [ ] Kiểm tra gói có đủ `Dockerfile`, `main.py` và `solver/`.
- [ ] Loại key thật, cache, môi trường ảo và tệp phát sinh không cần thiết.
- [ ] Đối chiếu yêu cầu đóng gói với hướng dẫn chính thức.

<a id="giới-hạn"></a>

## 🔭 Giới hạn

- Hướng tới XLSX OOXML không mã hóa và câu hỏi tiếng Anh; chưa có OCR để đọc ảnh hoặc biểu đồ.
- Không hỗ trợ XLS/XLSB và không có engine tính lại công thức Excel. Cached value có thể thiếu hoặc lỗi thời.
- Ngày và số theo locale mơ hồ chưa được tự suy đoán toàn diện.
- Chỉ mục tiêu đề và section là gợi ý, chưa phải bộ phân đoạn mọi cấu trúc bảng.
- Bộ giải cục bộ chỉ bao phủ các mẫu đã triển khai; câu ngoài mẫu hoặc mơ hồ cần model.
- Hòa thứ hạng, tổng và nhóm con, đơn vị, phần trăm, bộ lọc và tên nhãn có thể cần diễn giải thêm.
- Workbook lớn có thể vượt context API vì chưa có cơ chế truy xuất vùng bảng tổng quát.
- API lỗi hoặc chậm có thể khiến kết quả chỉ hoàn thành một phần; `temperature=0` không bảo đảm phản hồi giống nhau giữa mọi lượt.

<a id="faq"></a>

## ❓ Câu hỏi thường gặp

<details>
<summary><strong>Có cần cài Excel, pandas hoặc openpyxl không?</strong></summary>

Không. Chương trình đọc XLSX bằng ZIP/XML và chỉ dùng thư viện chuẩn Python. Không cần Office hoặc GPU để chạy bộ giải này.

</details>

<details>
<summary><strong>Chưa có API key thì kiểm tra được gì?</strong></summary>

Bạn có thể chạy unit test, inspect, audit tiền xử lý và đánh giá CSV đã có. Chế độ giải hiện tại yêu cầu key trước khi điều phối bộ giải, kể cả khi câu hỏi thuộc mẫu cục bộ.

</details>

<details>
<summary><strong>Vì sao CSV có đủ ID nhưng một số đáp án trống?</strong></summary>

Chương trình luôn ghi các ID đầu vào. Nếu workbook lỗi, API lỗi, kế hoạch chưa hợp lệ sau lượt sửa hoặc hết thời gian, câu chưa giải được để trống và tiến trình trả mã 2. Xem `missing` và `errors` trong trace.

</details>

<details>
<summary><strong>Có thể thay model hoặc endpoint không?</strong></summary>

Có. Truyền `--openrouter-model` và `--openrouter-base-url`; endpoint phải tương thích với request chat completions mà `solver/client.py` gửi. Base URL là URL gốc, client tự nối `/chat/completions`.

</details>

<details>
<summary><strong>Tăng workers có luôn nhanh hơn không?</strong></summary>

Không bảo đảm. Workers giới hạn số workbook xử lý đồng thời; tăng giá trị có thể gặp giới hạn request hoặc không giúp khi chỉ có ít workbook. Dùng `benchmark.py --workers 4 10` để so sánh trên dữ liệu và dịch vụ thực tế.

</details>

<details>
<summary><strong>Banner và badge có cần dịch vụ ảnh bên ngoài không?</strong></summary>

Không. Hai hình là SVG lưu trong `docs/assets/`, có màu và chữ trực tiếp trong tệp. Giao diện hiển thị Markdown có thể khác nhau; phần sơ đồ cần trình xem hỗ trợ Mermaid.

</details>

<a id="đóng-góp"></a>

## 🤝 Đóng góp và quyền sử dụng

Khi mở rộng bộ giải, thêm trường hợp mẫu trong `solver/local.py`; khi bổ sung phép tính, cập nhật `solver/engine.py` cùng mô tả hàm trong `solver/client.py`. Chạy kiểm thử liên quan và bổ sung kiểm thử cho hành vi mới có rủi ro sai kết quả. Đánh giá lại API thật khi thay prompt hoặc logic lập kế hoạch.

Giữ dữ liệu đề gốc, lưu kết quả thử nghiệm trong `artifacts/` và mô tả rõ cách tái hiện lỗi khi chia sẻ vấn đề. Repository hiện chưa có tệp `LICENSE`; quyền sử dụng và phân phối mã nguồn, dữ liệu cần được xác nhận với chủ sở hữu tương ứng.

---

<div align="center">

**📊 Excel QA · AI2026 Bảng C**

Đọc dữ liệu · Lập kế hoạch · Tính toán · Truy nguồn

[🚀 Chạy nhanh](#chạy-nhanh) · [📚 Tài liệu ứng dụng](Public%20data%201/README.md) · [🧹 Rà soát tiền xử lý](Public%20data%201/PREPROCESS_REVIEW.md)

</div>
