# Excel QA — AI2026 Bảng C

Hệ thống trả lời câu hỏi tiếng Anh trên bảng tính Excel theo giao diện nộp bài Bảng C của cuộc thi AI2026. Chương trình chuẩn hóa dữ liệu trong bộ nhớ, giải bằng Python khi nhận diện được mẫu rõ ràng và dùng AI lập kế hoạch cho các câu còn lại. Python thực hiện phép tính và ghi đáp án cuối cùng vào CSV.

**Bản chuẩn hiện tại: v7**, tên dùng trong các đợt benchmark của dự án, không phải mã phiên bản Git hoặc phiên bản do ban tổ chức quy định.

**Dữ liệu đề được giữ nguyên:** PDF, `queries.json`, toàn bộ Excel và `sample_submission.csv`. Kết quả phát triển được ghi riêng trong `artifacts/`.

## Mục lục

1. [Kết quả đã kiểm chứng](#1-kết-quả-đã-kiểm-chứng)
2. [Cấu trúc dự án](#2-cấu-trúc-dự-án)
3. [Môi trường](#3-môi-trường)
4. [Chạy nhanh bằng PowerShell](#4-chạy-nhanh-bằng-powershell)
5. [Dữ liệu đầu vào và đầu ra](#5-dữ-liệu-đầu-vào-và-đầu-ra)
6. [Tham số dòng lệnh](#6-tham-số-dòng-lệnh)
7. [Pipeline và kiến trúc](#7-pipeline-và-kiến-trúc)
8. [Tiền xử lý](#8-tiền-xử-lý)
9. [Ngôn ngữ biểu thức](#9-ngôn-ngữ-biểu-thức)
10. [Log, trace và mã thoát](#10-log-trace-và-mã-thoát)
11. [Kiểm thử](#11-kiểm-thử)
12. [Benchmark](#12-benchmark)
13. [Docker Linux amd64](#13-docker-linux-amd64)
14. [Đóng gói bài nộp](#14-đóng-gói-bài-nộp)
15. [Xử lý lỗi](#15-xử-lý-lỗi)
16. [Giới hạn và phát triển tiếp](#16-giới-hạn-và-phát-triển-tiếp)

## 1. Kết quả đã kiểm chứng

Benchmark v7 trên bộ công khai **20 câu, 10 workbook**, sử dụng `--workers 10`:

| Lượt | Số câu đúng | Exact match accuracy | Thời gian toàn tiến trình | Mã thoát |
|---|---:|---:|---:|---:|
| 1 | 20/20 | 100% | 25,60 giây | 0 |
| 2 | 20/20 | 100% | 29,63 giây | 0 |
| 3 | 20/20 | 100% | 31,55 giây | 0 |

- Trung bình: **28,93 giây**; trung vị: **29,63 giây**.
- Cả ba lượt đạt mục tiêu **dưới 120 giây** của dự án. PDF hướng dẫn được cung cấp chưa nêu giới hạn thời gian chấm; 120 giây là mục tiêu người dùng đặt.
- Kết quả gốc ở `artifacts/benchmark_v7/summary.json` nếu còn lưu trên máy phát triển.
- **19/19 test** hiện tại đã chạy đạt trên máy phát triển.
- Audit 10 workbook mất khoảng **0,15–0,18 giây**, chuẩn hóa biểu diễn 79 ô, không có lỗi tải workbook.

Đây là số liệu trên bộ công khai và môi trường đã đo. Chưa bảo đảm accuracy trên bộ ẩn, p95 dài hạn hoặc thời gian trên mọi máy/API. Ba lượt chỉ kiểm tra độ ổn định bước đầu.

**Docker:** đã có Dockerfile, không GPU và không dependency Python bên ngoài. Chưa build/chạy container thực tế trong phiên phát triển vì máy chưa có Docker; cần xác nhận Linux amd64 trước khi nộp chính thức.

## 2. Cấu trúc dự án

```text
Public data 1/
├── Dockerfile
├── .dockerignore
├── .gitignore
├── main.py                    # CLI, lịch xử lý, deadline, CSV
├── evaluate.py                # Đánh giá exact match
├── benchmark.py               # Đo nhiều lượt/cấu hình
├── requirements.txt           # Không có dependency bên ngoài
├── README.md
├── PREPROCESS_REVIEW.md        # Trường hợp biên và giới hạn
├── solver/
│   ├── __init__.py
│   ├── workbook.py            # Đọc XLSX và metadata
│   ├── preprocess.py          # Chuẩn hóa và chỉ mục cấu trúc
│   ├── local.py               # Lập kế hoạch Python theo mẫu rõ ràng
│   ├── client.py              # Gọi API và đọc kế hoạch JSON
│   └── engine.py              # Thông dịch biểu thức, định dạng
├── tests/
│   ├── test_project.py
│   └── test_preprocess.py
├── queries.json               # Dữ liệu đề, giữ nguyên
├── sample_submission.csv      # Đáp án mẫu, giữ nguyên
├── xlsx_files/                # Excel đề, giữ nguyên
└── artifacts/                 # Sinh trong quá trình chạy
```

`main.py` và các module giải trong `solver/` không đọc `sample_submission.csv`. Chỉ công cụ đánh giá/benchmark đọc tệp mẫu để so sánh kết quả sau khi giải.

## 3. Môi trường

### 3.1. Python và thư viện

- Python **3.12 trở lên** theo môi trường dự án.
- Máy phát triển đã chạy bằng Python **3.14.6**; Dockerfile sử dụng Python **3.12**.
- Chương trình chỉ dùng **thư viện chuẩn Python**: không cần `pip install`, `pandas`, `openpyxl`, Office hoặc GPU.
- `requirements.txt` chỉ chứa ghi chú, không liệt kê gói bên ngoài. Lệnh `python -m pip install -r requirements.txt` là tùy chọn và không cài thêm gói.
- Cần mạng tới API, key hợp lệ, quyền gọi model và số dư/hạn mức phù hợp khi thử nghiệm thật.

Kiểm tra Python:

```powershell
python --version
```

Nếu Windows chỉ nhận Python Launcher, thử `py -3 --version`, rồi dùng lệnh Python tương ứng thay `python` trong các ví dụ.

### 3.2. API key và dữ liệu gửi API

Tạo API key trong tài khoản OpenRouter của bạn và đặt biến môi trường `OPENROUTER_API_KEY`. Không lưu khóa thật vào mã nguồn, Dockerfile, README, trace hoặc ZIP.

Theo PDF, hệ thống chấm truyền key qua `--openrouter-key` lúc chạy. Key cá nhân phục vụ phát triển và kiểm thử.

Các câu chưa được bộ giải Python xử lý sẽ gửi câu hỏi và biểu diễn workbook tới API. Chạy giải/benchmark thật sử dụng hạn mức và có thể phát sinh chi phí. Unit test, đánh giá CSV, inspect và audit tiền xử lý không cần gọi API thật.

## 4. Chạy nhanh bằng PowerShell

**Copy từng khối lệnh riêng, nhấn Enter và chờ hoàn tất. Không copy dấu nhắc `PS ...>` hoặc các dòng log.**

### Bước 1 — Vào thư mục dự án

```powershell
cd "C:\Users\Admin\Documents\Sáng Tạo Trẻ QG\Public data 1"
```

### Bước 2 — Đặt key

Thay `KEY_CUA_BAN` bằng key thật:

```powershell
$env:OPENROUTER_API_KEY = 'KEY_CUA_BAN'
```

Biến này chỉ tồn tại trong cửa sổ PowerShell hiện tại và được Python con kế thừa. Mở cửa sổ mới cần đặt lại. Không gửi key khi chia sẻ log.

### Bước 3 — Giải đề

```powershell
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/submission.csv --trace artifacts/trace.json --workers 10
```

Chờ dòng `"event": "finished"` và dấu nhắc PowerShell xuất hiện trở lại.

### Bước 4 — Xem mã thoát

Chạy ngay sau tiến trình cần kiểm tra:

```powershell
$LASTEXITCODE
```

### Bước 5 — Đánh giá accuracy

```powershell
python evaluate.py --prediction artifacts/submission.csv --reference sample_submission.csv
```

Kết quả đúng toàn bộ bộ công khai có dạng:

```json
{
  "correct": 20,
  "total": 20,
  "exact_match_accuracy": 1.0,
  "extra_ids": [],
  "mismatches": []
}
```

### Bước 6 — Xem CSV nếu cần

```powershell
Get-Content -Encoding UTF8 artifacts/submission.csv
```

Chương trình tự tạo thư mục đầu ra. Muốn giữ kết quả cũ, dùng tên khác như `submission_trial2.csv` và `trace_trial2.json`.

## 5. Dữ liệu đầu vào và đầu ra

### 5.1. Excel

`--xlsx-dir` trỏ tới thư mục workbook. Chương trình tải các tệp được `file_name` trong câu hỏi tham chiếu và đọc mọi sheet của các workbook đó.

Hỗ trợ XLSX OOXML không mã hóa. Tên tệp không cố định; dữ liệu và đường dẫn phải được lấy từ đầu vào thực tế.

### 5.2. Câu hỏi JSON

Tệp UTF-8, có thể có BOM, cấu trúc mảng:

```json
[
  {
    "id": "example_q001",
    "file_name": "example.xlsx",
    "query": "What is the total? Answer with only the integer."
  }
]
```

| Trường | Yêu cầu |
|---|---|
| `id` | Chuỗi/số nguyên, không rỗng, duy nhất; xuất CSV dưới dạng chuỗi |
| `file_name` | Chuỗi không rỗng; sau resolve phải nằm trong `--xlsx-dir` |
| `query` | Chuỗi câu hỏi không rỗng |

Các ví dụ trong README chỉ minh họa định dạng; không thay đổi `queries.json` của đề. ID trùng, query rỗng và path vượt thư mục dữ liệu bị từ chối.

### 5.3. CSV kết quả

Đầu ra UTF-8 với đúng hai cột `id,answer`, theo thứ tự câu hỏi:

```csv
id,answer
example_q001,11
example_q002,"40.60, 37.60"
```

- Mỗi ID xuất hiện đúng một lần.
- `answer` chỉ chứa đáp án cuối, không có log/lời giải.
- Đáp án chứa dấu phẩy được thư viện CSV đặt trong dấu ngoặc kép.
- Output phải khác tệp queries và nằm ngoài thư mục Excel. Trace phải khác output/queries và nằm ngoài thư mục Excel.
- Khi còn câu chưa giải được, ghi đủ ID nhưng để trống câu thiếu, thoát mã 2. Đây là kết quả một phần, chưa đạt mục tiêu bài giải đầy đủ.

## 6. Tham số dòng lệnh

### 6.1. Sáu tham số hệ thống chấm

| Tham số | Yêu cầu / mặc định |
|---|---|
| `--xlsx-dir` | Bắt buộc, thư mục workbook |
| `--queries` | Bắt buộc, tệp câu hỏi |
| `--output` | Bắt buộc, đường dẫn kết quả |
| `--openrouter-key` | Key lúc chạy; nếu không truyền lấy từ `OPENROUTER_API_KEY` |
| `--openrouter-model` | Mặc định `qwen/qwen3.7-flash`, theo PDF được cung cấp |
| `--openrouter-base-url` | Mặc định `https://openrouter.ai/api/v1` |

Hệ thống chấm truyền cả sáu tham số được hỗ trợ. Model/key/base URL nhận lúc chạy được dùng thực tế. Chế độ giải yêu cầu key; hai chế độ inspect/preprocess không cần key.

Ví dụ đầy đủ bằng biến môi trường đã đặt:

```powershell
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/submission.csv --openrouter-key "$env:OPENROUTER_API_KEY" --openrouter-model qwen/qwen3.7-flash --openrouter-base-url https://openrouter.ai/api/v1
```

### 6.2. Tham số phát triển

| Tham số | Mặc định | Ý nghĩa |
|---|---:|---|
| `--workers` | 10 | Workbook đồng thời tối đa, ≥ 1 |
| `--time-budget` | 110 | Ngân sách chung tính bằng giây, ≥ 5 |
| `--request-timeout` | 60 | Timeout socket mỗi request API, > 0 |
| `--trace` | Không ghi | Đường dẫn trace JSON tùy chọn |
| `--inspect-only` | Tắt | Xuất biểu diễn bảng đã chuẩn hóa, không gọi API |
| `--preprocess-only` | Tắt | Xuất audit tiền xử lý, không gọi API |

Chọn một trong hai chế độ inspect/preprocess mỗi lệnh. Trong hai chế độ này, `--output` là JSON thay vì CSV.

Xem trợ giúp:

```powershell
python main.py --help
```

## 7. Pipeline và kiến trúc

```mermaid
flowchart TD
    A[Đọc tham số và câu hỏi] --> B[Đọc workbook]
    B --> C[Chuẩn hóa và lập chỉ mục trong bộ nhớ]
    C --> D{Nhận diện mẫu rõ ràng?}
    D -->|Có| E[Python lập kế hoạch]
    D -->|Chưa đủ chắc chắn| F[AI lập kế hoạch theo workbook]
    E --> G[Python thông dịch và tính]
    F --> G
    G --> H{Kiểm tra dữ liệu và định dạng}
    H -->|Lỗi, còn lượt và thời gian| I[AI sửa với kế hoạch lỗi trước]
    I --> G
    H -->|Hợp lệ| J[Giữ kết quả và ô nguồn]
    J --> K[Ghi CSV và trace]
```

### 7.1. Đọc workbook

`workbook.py` dùng `zipfile` và XML trong thư viện chuẩn. Giữ tên sheet, tọa độ, shared/inline strings, ô gộp, kiểu/style, trạng thái ẩn và cached value của công thức. Không chạy Excel, không tính lại công thức.

### 7.2. Bộ giải Python theo mẫu

`local.py` hỗ trợ một số dạng nhận diện rõ:

- Xếp hạng tuổi tại ngày nhập học, lấy họ hoặc điểm; điểm cao nhất trong nhóm trẻ nhất.
- Chênh lệch hai nhóm tuổi trên tất cả ngành; ngành có số lao động cao nhất ở một nhóm tuổi.
- Nhóm giờ có tỷ lệ lao động nông nghiệp cao nhất.
- Tổng lao động gia đình không lương nông nghiệp trên tất cả nhóm tuổi, ưu tiên hàng tổng công bố.
- Xếp hạng danh sách ngành được nêu rõ, giữ tên đầu ra mà câu hỏi yêu cầu.

Địa chỉ ô được tìm từ cấu trúc/nhãn thực tế. Không tra đáp án theo ID, tên file hoặc ô cố định. Khi mơ hồ hoặc ngoài mẫu hỗ trợ, chuyển sang AI. Trace ghi `provider: "local"`, `attempt: 0` cho câu được giải tại đây.

### 7.3. AI lập kế hoạch

Các câu còn lại được gộp theo workbook. Tối đa `--workers` workbook gửi yêu cầu đồng thời. AI trả JSON kế hoạch, Python tính toán.

Mỗi workbook tối đa **hai lượt API**: lượt đầu và một lượt sửa câu lỗi. Lượt sửa nhận lỗi cùng kế hoạch trước để giữ ngữ cảnh. Không có vòng AI kiểm chứng riêng cho mọi câu hợp lệ.

### 7.4. Kiểm tra và xuất

Kiểm tra ID kế hoạch, sheet/ô, kiểu, biểu thức được phép, tham chiếu nguồn và định dạng. Một số điều kiện ngữ nghĩa được kiểm tra, ví dụ câu tuổi phải có xếp hạng, trung bình tất cả mức học vấn không bỏ sót cột số của hàng chọn.

Đây chưa phải bộ xác minh ngữ nghĩa tổng quát: kế hoạch chạy được vẫn có thể chọn sai ô. Accuracy phải được đánh giá riêng.

Kết quả từng lượt được giữ trước khi chờ lượt sửa. CSV được ghi tệp tạm rồi thay thế đường dẫn cuối bằng `os.replace`.

## 8. Tiền xử lý

Tự chạy khi tải workbook. Mọi thay đổi nằm trong bộ nhớ; `raw_sheets` giữ giá trị gốc.

### 8.1. Các nhóm xử lý

| Nhóm | Hành vi |
|---|---|
| Text | NFKC, khoảng trắng, xuống dòng, ký tự vô hình, nối từ bị ngắt dòng |
| Số chữ | Nhận dạng số Anh rõ ràng, phân cách nghìn hợp lệ, âm, ngoặc âm, scientific notation |
| Mã | Giữ chuỗi số 0 đầu, ví dụ `0012` |
| Phần trăm | Phân biệt điểm phần trăm dạng chữ và fraction lưu trong ô định dạng phần trăm |
| Ngày | Giữ serial; đổi ISO rõ ràng theo hệ 1900/1904 |
| Cấu trúc | Chỉ mục ô gộp, lớp tiêu đề, nhãn lặp, section candidates |
| Chất lượng | Cảnh báo missing marker, số mơ hồ, Excel error, công thức thiếu cache |
| Ẩn | Ghi nhận sheet/hàng/cột ẩn, không tự bỏ dữ liệu |
| Câu hỏi | Chuẩn hóa và suy ra format/số thành phần khi yêu cầu rõ |

Không đổi ô thiếu thành 0, không điền lan số liệu vào ô trống, không tự nhân đơn vị nghìn. Header/section là gợi ý cần đối chiếu với dữ liệu thực tế.

### 8.2. Xuất audit không gọi API

```powershell
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/preprocess_audit.json --preprocess-only
```

Xem tệp:

```powershell
Get-Content -Encoding UTF8 artifacts/preprocess_audit.json
```

| Trường | Nội dung |
|---|---|
| `workbooks` | Báo cáo theo workbook/sheet |
| `changes` | Ô, giá trị gốc và sau chuẩn hóa |
| `warnings` | Trường hợp cần kiểm tra |
| `column_headers` | Các lớp tiêu đề ứng viên theo số thứ tự cột |
| `section_candidates` | Hàng ứng viên tiêu đề nhóm/ghi chú |
| `repeated_row_labels` | Nhãn xuất hiện ở nhiều tọa độ |
| `percent_text_cells` | Ô phần trăm dạng chữ đã chuyển sang số hiển thị |
| `native_percent_fraction_cells` | Ô phần trăm giữ fraction lưu trong Excel |
| `queries` | Đặc trưng câu hỏi, định dạng đầu ra nhận diện được |
| `load_errors` | Workbook không tải được |

Các trường chi tiết sheet nằm trong `workbooks[...].sheets[...]`. Audit chứa thay đổi/chỉ mục; **không phải JSON đầy đủ dùng thay Excel**.

### 8.3. Xem biểu diễn bảng

```powershell
python main.py --xlsx-dir xlsx_files --queries queries.json --output artifacts/workbooks.json --inspect-only
```

JSON này chứa biểu diễn văn bản theo ô và ngữ cảnh, phục vụ kiểm tra. CLI hiện vẫn lấy XLSX làm đầu vào, chưa tải cache JSON thay thế.

### 8.4. Excel so với JSON cache

Phép đo riêng trên máy phát triển, trung vị 10 lượt cho 10 workbook:

| Cách nạp | Thời gian |
|---|---:|
| Excel và tiền xử lý | 127,07 ms |
| JSON chuẩn hóa đã có sẵn | 8,16 ms |

JSON chưa tính chi phí tạo lần đầu. Khoản tiết kiệm khoảng 0,12 giây nhỏ so với API nên bản hiện tại không cần cache. Nếu thêm cache sau này phải kiểm tra hash nguồn/cấu hình để tránh dữ liệu cũ.

Chi tiết giới hạn: [PREPROCESS_REVIEW.md](PREPROCESS_REVIEW.md).

## 9. Ngôn ngữ biểu thức

Ví dụ kế hoạch minh họa:

```json
{
  "plans": [
    {
      "id": "example_q001",
      "sheet": "Sheet1",
      "expression": "ABS(V(\"B10\")-V(\"B11\"))",
      "format": "integer"
    }
  ]
}
```

`engine.py` thông dịch AST theo danh sách cho phép, không dùng `eval`, truy cập thuộc tính hoặc chạy mã Python tùy ý từ model.

| Hàm | Công dụng |
|---|---|
| `V("A1")`, `V("A1", "Sheet2")` | Đọc ô ở sheet chọn hoặc sheet chỉ định |
| `R("B3:B22")` | Đọc vùng liên tục, theo hàng rồi cột; không tự bỏ ô thiếu |
| `SUM`, `MEAN`, `MIN`, `MAX`, `ABS` | Tổng, trung bình, cực trị, trị tuyệt đối |
| `ABS_VALUES(list)` | Trị tuyệt đối từng phần tử |
| `ARGMAX(labels, values)` | Nhãn tại giá trị lớn nhất |
| `ARGMAX_RANGE(label_range, value_range, absolute)` | Hai vùng dọc; chỉ bỏ hàng khi cả hai ô thiếu |
| `RANK(labels, values, descending)` | Xếp nhãn theo giá trị |
| `AGE_RANK(labels, births, admissions, descending)` | Xếp theo chênh lệch ngày nhập học và sinh |
| `TAKE(list, n)`, `ITEM(list, i)` | Lấy n phần tử đầu/phần tử thứ i; chỉ số bắt đầu từ 0 |
| `JOIN(list, separator)` | Ghép văn bản; separator mặc định dấu phẩy và một khoảng trắng |

Hỗ trợ thêm `+ - * /`, các so sánh được định nghĩa và chỉ số nguyên trên danh sách. Keyword chỉ được cho phép riêng ở một số hàm.

Format gồm: `integer`, `decimal2`, `number`, `yes_no`, `text`, `list_integer`, `list_decimal2`. Phép tính trung gian dùng Python int/float; format hai chữ số dùng Decimal `ROUND_HALF_UP`, giữ `40.60` và chuẩn hóa âm gần 0 thành `0.00`.

## 10. Log, trace và mã thoát

### 10.1. Log stderr

| Sự kiện | Ý nghĩa |
|---|---|
| `request_started` | Bắt đầu lượt API cho các ID |
| `request_finished` | Thời gian và lỗi còn lại của lượt |
| `workbook_complete` | Số câu đã giải/lỗi trong workbook |
| `deadline_reached` | Hết thời gian chờ chung |
| `finished` | CSV đã ghi, số câu có đáp án và ID thiếu |
| `preprocessed` / `inspected` | Hoàn thành chế độ không dùng API |
| `fatal` | Lỗi không hoàn thành được luồng xử lý |

Log JSON tách khỏi CSV. `solved: 20` hoặc `errors: {}` chưa đồng nghĩa đúng 20 câu; cần đánh giá với đáp án chuẩn.

### 10.2. Trace JSON

- `elapsed_seconds`: thời gian trong chương trình.
- `answers`: kế hoạch, nguồn ô, đáp án, lượt xử lý từng câu.
- `errors`: lỗi chưa khắc phục.
- `missing`: ID chưa có đáp án.

Trace giúp truy nguyên nhưng không chứng minh mọi lựa chọn ô đều đúng. Không ghi API key vào trace. Tệp có thể chứa dữ liệu bảng/câu hỏi; kiểm tra trước khi chia sẻ.

### 10.3. Mã thoát

| Mã | Tình huống |
|---|---|
| 0 | Ghi xong bài giải, không thiếu câu; hoặc inspect/preprocess thành công |
| 1 | Lỗi đầu vào/luồng được báo `fatal` |
| 2 | Còn câu thiếu/lỗi tải workbook; hoặc argparse báo lỗi tham số |

`evaluate.py` trả 0 nếu khớp toàn bộ và không có ID thừa; trả 1 khi sai/thiếu/thừa. Lỗi đọc CSV/tệp cũng làm công cụ thất bại.

## 11. Kiểm thử

Chạy tại thư mục có bộ công khai:

```powershell
python -m unittest discover -s tests -v
```

Các test bao gồm:

- Đọc workbook thật, ô gộp, serial ngày, chuẩn hóa text/số.
- XLSX tổng hợp: ISO date, hệ 1900/1904, dữ liệu ẩn, missing marker, lỗi Excel, công thức thiếu cache.
- Định dạng, số lớn, âm 0 và đáp án danh sách.
- Chặn biểu thức ngoài phạm vi, ô thiếu và kiểu sai.
- API giả lập: truyền cấu hình, sửa lỗi, ghi CSV/trace và deadline.
- Cô lập workbook hỏng và chặn ghi đè đầu vào.
- Thay số liệu, ID, tên sheet và dịch hàng/cột trong mẫu hỗ trợ.
- Tuổi hòa, bộ lọc chưa hỗ trợ, tổng đã công bố và thứ tự xếp hạng thay đổi theo dữ liệu.

Test không gọi API thật. Một số test cần Excel/queries công khai trong workspace, không nằm trong ZIP runtime tối thiểu. Dữ liệu tổng hợp được tạo riêng trong thư mục tạm.

Kiểm tra hash tệp đầu vào đã được thực hiện trong đợt audit và không phát hiện thay đổi; chương trình chưa tự lưu manifest hash lịch sử cho mọi lượt chạy.

## 12. Benchmark

### 12.1. Cấu hình v7

**Có gọi API thật và phát sinh chi phí theo tài khoản.** Dùng thư mục mới để giữ kết quả cũ:

```powershell
python benchmark.py --runs 3 --workers 10 --output-dir artifacts/benchmark_new
```

Xem báo cáo:

```powershell
Get-Content -Encoding UTF8 artifacts/benchmark_new/summary.json
```

Mỗi lượt tạo `w10_run1.csv` (kết quả), `w10_run1.json` (trace), `w10_run1.log` (stderr), cùng `summary.json` tổng hợp. Các tên được dùng lại nếu chạy cùng thư mục; nên tạo thư mục mới cho mỗi phiên đo để tránh ghi đè/nhầm kết quả cũ.

### 12.2. Tham số benchmark

| Tham số | Mặc định | Ý nghĩa |
|---|---|---|
| `--runs` | 3 | Số lượt mỗi cấu hình |
| `--workers` | 4 | Một/nhiều cấu hình worker |
| `--xlsx-dir` | `xlsx_files` | Thư mục Excel |
| `--queries` | `queries.json` | Câu hỏi |
| `--reference` | `sample_submission.csv` | Đáp án chuẩn để đánh giá |
| `--output-dir` | `artifacts/benchmark` | Thư mục lưu kết quả |
| `--model` | `qwen/qwen3.7-flash` | Model của CLI con |
| `--base-url` | `https://openrouter.ai/api/v1` | API base URL |

Lưu ý: mặc định worker của benchmark là **4**, của main là **10**. Khi đo cấu hình v7 cần truyền rõ `--workers 10`.

So sánh nhiều cấu hình nếu có nhu cầu:

```powershell
python benchmark.py --runs 3 --workers 4 6 10 --output-dir artifacts/benchmark_workers
```

Các lượt/cấu hình chạy tuần tự; trong mỗi lượt workbook chạy song song. Công cụ đo toàn tiến trình con, có timeout ngoài 120 giây; báo từng lượt, median, p95 nearest-rank và mean accuracy. Ba mẫu chỉ cho ước lượng p95 sơ bộ.

### 12.3. Cách kiểm soát thời gian

- CLI đặt ngân sách chung 110 giây, tối đa hai lượt API/workbook.
- Request dùng phần thời gian còn lại; worker chờ trong hàng đợi không có ngân sách riêng.
- Timeout socket không phải giới hạn thời gian tường tuyệt đối của toàn request.
- Giữ đáp án từng lượt trước khi sửa; đến deadline ghi kết quả và kết thúc worker đang chờ ở entrypoint CLI.
- Đọc/chuẩn hóa workbook diễn ra trước khi lập lịch API và chưa có cơ chế ngắt cứng riêng.

Vì vậy không bảo đảm 120 giây với tệp cực lớn, ổ đĩa treo hoặc mọi điều kiện môi trường. Thời gian build Docker không tính trong runtime.

Ưu tiên giảm lỗi ngữ nghĩa, retry và dùng Python khi nhận diện chắc chắn. Tăng worker quá mức có thể gây 429. Sau thay prompt/quy tắc/chuẩn hóa, chạy test rồi benchmark thật lại.

## 13. Docker Linux amd64

Quy trình dưới đây cần kiểm chứng trên máy có Docker chạy Linux containers. Phiên phát triển hiện chưa có kết quả chạy container thực tế.

### Bước 1 — Kiểm tra Docker

```powershell
docker version
```

### Bước 2 — Build

```powershell
docker build --platform linux/amd64 -t ai2026-bangc .
```

Dockerfile dùng `python:3.12-slim`, sao chép mã và khai báo:

```dockerfile
ENTRYPOINT ["python", "/app/main.py"]
```

Build cần registry để lấy base image. Runtime không tải thư viện Python bổ sung nhưng vẫn cần API cho các câu chưa giải local.

### Bước 3 — Tạo thư mục đầu ra

```powershell
New-Item -ItemType Directory -Force artifacts
```

### Bước 4 — Chạy container

Đặt biến `OPENROUTER_API_KEY` trong cùng PowerShell, rồi chạy:

```powershell
docker run --rm --platform linux/amd64 --env OPENROUTER_API_KEY --mount "type=bind,source=$($PWD.Path),target=/input,readonly" --mount "type=bind,source=$($PWD.Path)\artifacts,target=/output" ai2026-bangc --xlsx-dir /input/xlsx_files --queries /input/queries.json --output /output/submission_docker.csv --trace /output/trace_docker.json
```

`/input` được mount chỉ đọc; `/output` ánh xạ tới artifacts để ghi. Không thêm `python main.py` sau tên image vì ENTRYPOINT đã định nghĩa.

### Bước 5 — Đánh giá

```powershell
python evaluate.py --prediction artifacts/submission_docker.csv
```

Hệ thống chấm có thể truyền trực tiếp key/model/base URL sau tên image; CLI hỗ trợ đủ ba tham số đó.

## 14. Đóng gói bài nộp

Theo PDF được cung cấp: một ZIP ≤ 100 MB, tên theo đội, Dockerfile ở gốc, image Linux amd64 không GPU, chứa mã/thư viện, không kèm key. Chương trình nhận tham số, giữ nguyên `/input` và ghi CSV đúng quy định.

### 14.1. Tạo ZIP tối thiểu

Thay `TEN_DOI.zip` bằng tên đội thật. Lệnh chỉ lấy runtime/tài liệu, không lấy dữ liệu đề, artifacts, key hoặc pycache:

```powershell
python -c "from pathlib import Path; from zipfile import ZipFile, ZIP_DEFLATED; paths=[Path('Dockerfile'),Path('main.py'),Path('README.md'),Path('PREPROCESS_REVIEW.md'),*Path('solver').glob('*.py')]; archive=ZipFile('TEN_DOI.zip','w',ZIP_DEFLATED); [archive.write(path,path.as_posix()) for path in paths]; archive.close()"
```

Lệnh ghi lại ZIP nếu tên đó đã tồn tại, không sửa nguồn/đề.

### 14.2. Kiểm tra ZIP

```powershell
python -c "from pathlib import Path; from zipfile import ZipFile; p=Path('TEN_DOI.zip'); z=ZipFile(p); names=z.namelist(); print('\n'.join(names)); print('Bytes:',p.stat().st_size); assert 'Dockerfile' in names; assert p.stat().st_size <= 100000000; assert z.testzip() is None; z.close()"
```

Cấu trúc:

```text
TEN_DOI.zip
├── Dockerfile
├── main.py
├── README.md
├── PREPROCESS_REVIEW.md
└── solver/
    └── ...các module .py...
```

Không nén thư mục cha làm Dockerfile nằm dưới `Public data 1/Dockerfile`. `excel_qa_project.zip` do dự án cung cấp là gói phát triển có thể kèm công cụ/test; cần đổi tên theo đội nếu dùng nộp. Không cần đóng gói CSV dự đoán hoặc đáp án mẫu theo hướng dẫn hiện có.

### 14.3. Kiểm tra cuối

| Hạng mục | Cần xác nhận |
|---|---|
| Dữ liệu đề | PDF, JSON, Excel và đáp án mẫu giữ nguyên |
| Test/benchmark | Test đạt, CSV hợp lệ, accuracy và thời gian đạt mục tiêu |
| Docker | Build/chạy thật Linux amd64 |
| Đường dẫn | Dùng tham số, không phụ thuộc path Windows máy phát triển |
| Key | Không có khóa thật trong ZIP hoặc cấu hình đóng gói |
| ZIP | Dockerfile ở gốc, đủ module, đúng tên đội, ≤ 100 MB |

## 15. Xử lý lỗi

| Triệu chứng | Cách kiểm tra |
|---|---|
| Không nhận `python` | Kiểm tra cài Python/PATH, thử `py -3`, mở lại terminal |
| Không mở được `main.py` | `cd` đúng thư mục dự án |
| Thiếu key | Đặt biến môi trường trong cùng PowerShell |
| HTTP 401/403 | Kiểm tra key/quyền tài khoản; không chia sẻ key |
| HTTP 402 | Kiểm tra số dư/hạn mức API |
| HTTP 429 | Giảm workers, kiểm tra rate limit, tránh chạy benchmark đồng thời |
| Model không phục vụ | Đối chiếu model được cấp; khi chấm dùng giá trị hệ thống truyền |
| Transport failure | Kiểm tra mạng/proxy/base URL |
| Missing cell | Xem vùng ô, header, sheet và kế hoạch trong trace |
| Numeric values error | Có ô chữ/thiếu dữ liệu/nhầm vùng nhãn và số |
| Unsupported expression | Model sinh ngoài ngôn ngữ; xem lượt sửa và trace |
| Answer must reference workbook cells | Model trả literal thay vì kế hoạch có nguồn |
| Deadline hoặc còn missing | CSV là kết quả một phần; xem request chậm/lỗi |
| Solved đủ nhưng accuracy thấp | Đối chiếu mismatches và ô nguồn; có thể sai ngữ nghĩa |
| PermissionError khi ghi CSV | Đóng Excel đang mở kết quả, kiểm tra quyền thư mục |
| Tiếng Việt hiển thị sai | Dùng `Get-Content -Encoding UTF8`; tệp lưu UTF-8 |
| Không nhận `docker` | Cần cài và khởi động Docker trước khi test container |
| Docker mount lỗi | Kiểm tra Linux containers, path nguồn và quyền chia sẻ thư mục |

Khi cần hỗ trợ, gửi dòng finished, kết quả evaluate và trace liên quan; không gửi API key.

## 16. Giới hạn và phát triển tiếp

### 16.1. Giới hạn

- Hướng tới XLSX có dữ liệu trong ô và câu hỏi tiếng Anh; chưa có OCR/chart/image.
- Không XLS/XLSB, workbook mã hóa hoặc tính lại công thức.
- Cached formula có thể thiếu/lỗi thời; ngày/số locale mơ hồ chưa được giải quyết toàn diện.
- Chỉ mục header/section chưa là bộ phân đoạn bảng tổng quát.
- Local chỉ áp dụng cho mẫu/cấu trúc rõ; một số mẫu dựa vào nhãn cột đầu, bố cục khác có thể cần AI.
- Hòa thứ hạng, nhóm chồng lấn, phần trăm, đơn vị và tên mở rộng cần quy ước đúng theo câu hỏi.
- Gửi toàn workbook có thể vượt context/tăng chi phí ở bảng lớn; chưa có truy xuất vùng bảng tổng quát.
- `temperature=0` không bảo đảm kết quả API giống hệt mọi lượt.
- 100% trên 20 câu công khai chưa chứng minh đạt tối đa bộ ẩn.

### 16.2. Ưu tiên tiếp theo

1. Mở rộng dữ liệu biến thể có đáp án tính độc lập, tách tập sửa lỗi và đánh giá.
2. Cải thiện xác định phạm vi, tiêu đề và nhóm cha–con bằng cấu trúc có thể kiểm chứng.
3. Kiểm thử Docker và môi trường gần hệ thống chấm.
4. Chỉ thêm cache có hash hoặc truy xuất vùng bảng khi số liệu đo cho thấy cần thiết.

Mọi phát triển thực hiện trên mã và tài nguyên thử nghiệm riêng. Dữ liệu đề gốc luôn được giữ nguyên.
