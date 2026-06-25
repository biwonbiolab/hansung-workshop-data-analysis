# Foreign Student Dropout 3-Year Analysis and Intervention Plan

## 1. Year Alignment

The analysis uses the workbook body year (base_year), not the filename year. Dropout workbooks for 2023, 2024, and 2025 correspond to base years 2022, 2023, and 2024.

| base_year | enrolled | dropouts | dropout_rate | degree_dropouts | language_dropouts | exchange_dropouts |
|---:|---:|---:|---:|---:|---:|---:|
| 2022 | 364 | 16 | 4.4% | 16 | 0 | 0 |
| 2023 | 380 | 24 | 6.3% | 16 | 8 | 0 |
| 2024 | 400 | 13 | 3.3% | 11 | 2 | 0 |

## 2. Top Countries by 3-Year Dropouts

| country | enrolled_3yr | dropouts_3yr | dropout_rate_3yr |
|---|---:|---:|---:|
| 베트남 | 537 | 27 | 5% |
| 중국 | 308 | 9 | 2.9% |
| 몽골 | 71 | 7 | 9.9% |
| 미얀마 | 61 | 3 | 4.9% |
| 일본 | 77 | 2 | 2.6% |
| 홍콩 | 12 | 2 | 16.7% |
| 네팔 | 6 | 1 | 16.7% |
| 미국 | 5 | 1 | 20% |
| 이집트 | 2 | 1 | 50% |
| 우즈베키스탄 | 15 | 0 | 0% |

## 3. Priority Groups

Priority rule: dropouts >= 3, or enrolled >= 10 and dropout_rate >= 5%. Small denominators must not be ranked by rate alone.

| base_year | risk_group | enrolled | dropouts | dropout_rate | contribution | intervention |
|---:|---|---:|---:|---:|---:|---|
| 2022 | 베트남 / degree | 111 | 8 | 7.2% | 50% | Advisor review, first-term grade monitoring, mentoring, language support |
| 2022 | 몽골 / degree | 30 | 5 | 16.7% | 31.2% | Advisor review, first-term grade monitoring, mentoring, language support |
| 2023 | 베트남 / degree | 119 | 9 | 7.6% | 37.5% | Advisor review, first-term grade monitoring, mentoring, language support |
| 2023 | 베트남 / language_training | 54 | 6 | 11.1% | 25% | Attendance alert, living support check-in, visa/residence support |
| 2023 | 미얀마 / language_training | 29 | 2 | 6.9% | 8.3% | Attendance alert, living support check-in, visa/residence support |
| 2023 | 몽골 / degree | 21 | 2 | 9.5% | 8.3% | Advisor review, first-term grade monitoring, mentoring, language support |
| 2024 | 중국 / degree | 70 | 5 | 7.1% | 38.5% | Advisor review, first-term grade monitoring, mentoring, language support |
| 2024 | 베트남 / degree | 116 | 3 | 2.6% | 23.1% | Advisor review, first-term grade monitoring, mentoring, language support |

## 4. Intervention System

- Update early-warning lists at weeks 4, 8, and 12.
- Assign intensive management when at least two signals are present: weak first-term grades, attendance decline, no counseling contact, housing risk, registration or visa delay.
- Use student_level_schema.csv for the next phase: pseudonymous student-level joins across academic records, attendance, counseling, dormitory, language readiness, payment, and visa data.
- Target: keep total dropout rate at or below 3%, and reduce each country-program risk group below 5%.

## 5. Validation

See dropout_validation.csv for country totals, program totals, and base-year alignment checks.
