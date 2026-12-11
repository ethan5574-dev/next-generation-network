# Bảng đối chiếu nguồn: Giải pháp kỹ thuật của hệ thống Amazon Leo

Dùng khi trình bày: mỗi dòng ghi nội dung, nguồn, vị trí trong nguồn và **câu nguyên văn** để tìm nhanh (Ctrl/Cmd+F trong PDF hoặc trang web).
Số nguồn [n] trùng với danh mục Tài liệu tham khảo trong báo cáo và slide. Truy cập ngày 11/12/2026.

## Danh mục nguồn và đường dẫn

| # | Nguồn | Link |
|---|---|---|
| 1 | FCC 20-102, Order and Authorization (30/7/2020) | https://docs.fcc.gov/public/attachments/FCC-20-102A1.pdf |
| 2 | FCC DA 23-114, Orbital Debris Modification (08/2/2023) | https://docs.fcc.gov/public/attachments/DA-23-114A1_Rcd.pdf |
| 3 | FCC DA 24-224, Modification 3.232 vệ tinh (08/3/2024) | https://docs.fcc.gov/public/attachments/DA-24-224A1.pdf |
| 4 | FCC DA 26-553, Milestone Waiver (05/6/2026) | https://docs.fcc.gov/public/attachments/DA-26-553A1.pdf |
| 5 | Amazon – Everything you need to know about Amazon Leo | https://www.aboutamazon.com/news/innovation-at-amazon/what-is-amazon-project-kuiper |
| 6 | Amazon – Optical mesh network tests (14/12/2023) | https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-oisl-space-laser-december-2023-update |
| 7 | Amazon – Protoflight mission 100% success (16/11/2023) | https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-protoflight-mission-november-2023-update |
| 8 | Amazon – First look at customer terminals (14/3/2023) | https://www.aboutamazon.com/news/innovation-at-amazon/heres-your-first-look-at-project-kuipers-low-cost-customer-terminals |
| 9 | Amazon – Leo Ultra & enterprise preview (24/11/2025) | https://www.aboutamazon.com/news/amazon-leo/amazon-leo-satellite-internet-ultra-pro |
| 10 | Amazon – Aviation antenna (13/4/2026) | https://www.aboutamazon.com/news/amazon-leo/amazon-leo-aviation-antenna-gigabit-wifi |
| 11 | Amazon – Safe, sustainable operations in space (05/5/2023) | https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-space-safety |
| 12 | Amazon – Prototype deorbit (23/5/2024) | https://www.aboutamazon.com/news/innovation-at-amazon/amazon-project-kuiper-deorbit-satellites |
| 13 | Amazon – Amazon Leo mission updates (cập nhật 9/12/2026) | https://www.aboutamazon.com/news/innovation-at-amazon/project-kuiper-satellite-rocket-launch-progress-updates |
| 14 | Pachler et al., IEEE ICC Workshops 2021 (slide NITRD 2022) | https://dspace.mit.edu/handle/1721.1/145323 · https://www.nitrd.gov/nitrdgroups/images/2022/JET-Nils-Pachler-04192022.pdf |
| 15 | Darwish et al., IEEE Access 2022 (arXiv:2110.08654) | https://arxiv.org/pdf/2110.08654 |
| 16 | Mallama et al., arXiv:2601.07708 (12/1/2026) | https://arxiv.org/pdf/2601.07708 |

## Đối chiếu theo nội dung

### Tổng quan
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Đổi tên Project Kuiper → Amazon Leo ngày 13/11/2025 | [5], đầu bài | "retired that name on November 13, 2025, and adopted Amazon Leo as our permanent identity" |
| Kuiper là công ty con của Amazon | [1] cth.2, tr.2 | "Kuiper is a wholly-owned subsidiary of Amazon.com Services" |
| Cấp phép FSS + MSS băng Ka | [1] đ.1, tr.1 | "provide service using certain Fixed-Satellite Service (FSS) and Mobile-Satellite Service (MSS) Ka-band frequencies" |
| Ba thành phần hệ thống | [5] | "ground infrastructure, satellites, and customer terminals" |
| Thành phần theo hồ sơ FCC (SDN, TT&C…) | [1] đ.4, tr.2 | "gateway earth stations, customer terminals, “software-defined network” and satellite control functionality" |
| Luồng AWS → gateway Texas → vệ tinh → terminal | [7] | đoạn mô tả end-to-end network test (tìm "Texas") |

### Chòm sao, quỹ đạo
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| 3.236 vệ tinh, 98 mặt phẳng, 590/610/630 km | [1] đ.4, tr.2 | "operating 3,236 satellites in 98 orbital planes at altitudes of 590 km, 610 km, and 630 km" |
| 784 / 1.296 / 1.156 vệ tinh theo lớp (2020) | [1] cth.3, tr.2 | "At 590 km, Kuiper plans 28 orbital planes with 28 satellites per plane" |
| Vùng phủ 56°B–56°N | [1] đ.4, tr.2 | "continuous coverage to customers within approximately 56°N and 56°S latitude" |
| Không phục vụ phần lớn Alaska | [1] cth.5, tr.2 | "service cannot be provided to the majority of Alaska" |
| 5 pha, bắt đầu dịch vụ khi có 578 vệ tinh | [1] đ.5, tr.2 | "deployed in five phases, and service will begin once the first 578 satellites are launched" |
| Giảm còn 3.232 vệ tinh | [3] đ.1, tr.1 | "reduces the total number of satellites specified in its constellation from 3,236 to 3,232" |
| Bảng 4 lớp quỹ đạo (33°, 30°, 42°, 51,9°) | [3] đ.4, tr.2 | "seven hundred eighty-two satellites at 590 km altitude and 33 degrees inclination" |
| Gen2 3.212 VT, Polar 1.292 VT, mốc 2032/2035 | [4] cth.8, tr.2 | "authorized Amazon’s Gen2 system (3,212 satellites) and Polar system (1,292 satellites)" |
| Độ cao 590–630 km | [5]; [11] | "orbit between 590 and 630 kilometers" |
| Giữ độ cao trong ±9 km | [11] | "each satellite will operate within 9 kilometers of its assigned altitude" |
| Thả ở ~465 km rồi nâng lên 630 km (LE-04) | [13] Mission No. 16 | "raised to their assigned operational altitude of 392 miles (630 kilometers)" |
| Phóng vào 480 km, 51,9° rồi nâng lên 630 km | [16] mục 2, tr.1–2 | "injected into 51.9° inclination orbits at 480 km and then ascended to 630 km" |
| Chu kỳ 96,5–97,3 phút; v ≈ 7,5 km/s | **Học viên tự tính**: T = 2π√(a³/μ), v = √(μ/a); μ = 398 600 km³/s², R = 6 378 km; h từ [3] | – |

### Tần số
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Danh sách băng FSS/MSS được cấp | [1] đ.2, tr.1 | "17.7-17.8 GHz, 17.8-18.6 GHz, 18.8-19.3 GHz" |
| Băng cho customer links / gateway links / TT&C | [1] cth.7, tr.2 | "will be used for customer links", "will be used for gateway links", "will be used for TT&C downlinks" |
| EPFD Điều 22, Nghị quyết 85 | [1] đ.13–17, tr.4–5; đ.60 tr.22 | "favorable or “qualified favorable” finding in accordance with Resolution 85" |
| Aggregate EPFD, Nghị quyết 76 | [1] đ.28, tr.9; đ.59f tr.21 | "comply with ITU Resolution 76" |
| 27,5–28,35 GHz thứ cấp so với UMFUS | [1] đ.15, tr.5 | "secondary to the Upper Microwave Flexible Use Service (UMFUS)" |
| 17,8–18,3 GHz thứ cấp so với dịch vụ cố định | [1] đ.59h, tr.22 | "on a secondary basis with respect to the fixed service" |
| Băng V bổ sung 02/2026 | [4] cth.7, tr.2 | "37.5-42.0 GHz (space-to-Earth)" |
| Băng thông khả dụng 2,5/2,5 GHz; góc ngẩng 35°; 2 ăng-ten gateway | [14] slide 8 (bảng “Amazon”) | "Downlink / Uplink usable bandwidth (GHz) 2.5 / 2.5", "Elevation angle 35" |

### Năng lượng, vận hành, tuổi thọ
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Động cơ Hall + bình nhiên liệu | [11] | "hall-effect thruster", "holds enough propellant for the mission" |
| Tấm chắn Whipple cho ắc quy, máy tính bay, bình nhiên liệu | [11]; [2] đ.20, tr.7 | "Whipple shielding to protect all components, especially the battery and the propellant tank" |
| Pin mặt trời hoạt động danh định, thành công 100% | [7] | "100% success rate", "flight computers and solar arrays" |
| Chip Prometheus, 1 Tbps/vệ tinh | [8] | "process up to 1 terabit per second (Tbps) of traffic on board each satellite" |
| Ăng-ten parabol + mảng pha trên vệ tinh | [7] | "parabolic antennas, phased array antennas" |
| Chia sẻ ephemeris, Space-Track | [11]; [1] đ.62, tr.22 | "comply with the sharing of ephemeris data procedures" |
| Phối hợp chống va chạm nội bộ hệ thống | [2] đ.14, tr.5 | "will be maneuverable and working in concert as part of a coordinated system" |
| Tuổi thọ 7 năm; 6.472 vệ tinh trong 15 năm | [2] đ.9, tr.3 | "a targeted mission lifetime of seven years" |
| Rời quỹ đạo ≤ 355 ngày (chuẩn NASA 25 năm) | [1] đ.31, tr.9 | "deorbit satellites in no more than 355 days following completion of their mission" |
| Hạ cận điểm ~350 km; dưới ISS 400 km; xả nhiên liệu | [2] đ.21, tr.7 | "lowering the perigee of the satellite to approximately 350 kilometers" |
| Bắt đầu rời quỹ đạo sớm nếu tốn nhiều nhiên liệu | [2] đ.23 tr.8; đ.55 tr.13 | "Kuiper must initiate deorbit operations early" |
| Hạ quỹ đạo 2 vệ tinh nguyên mẫu (5/2024) | [12] | "actively deorbiting its two prototype satellites" |

### Mô hình triển khai
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Mốc 50% trước 30/7/2026, 100% trước 30/7/2029 | [1] đ.67b, tr.23 | "launch and operate 50 percent of its satellites no later than July 30, 2026" |
| Hệ quả không đạt mốc | [1] đ.68, tr.23 | "may result in Kuiper’s authorization being reduced" |
| 1.616 vệ tinh (50%), 3.232 (100%) | [4] đ.3, tr.2 | "required to deploy 1,616 satellites by July 30, 2026" |
| 5 vệ tinh/ngày (Kirkland), >80 lần phóng | [5] | "build up to five satellites per day", "secured more than 80 launches" |
| 30 vệ tinh/tuần | [4] cth.36, tr.5 | "scaling manufacturing capabilities to 30 satellites per week" |
| Danh sách 16 sứ mệnh, >200 sứ mệnh trong danh mục | [13] | danh sách "Previous missions"; "more than 200 missions" |
| LE-04 phóng 36 vệ tinh ngày 24/11/2026 | [13] Mission No. 16 | "Mission name: LE-04 (Leo Europe 4)", "Number of satellites: 36" |
| Tổng 432 vệ tinh phóng thành công tích lũy | **Học viên cộng** từ danh sách [13] (15 sứ mệnh thành công, không tính LV-01 mất 40 VT); khớp câu "more than 400 satellites to date" | – |
| Vulcan LV-01 mất vệ tinh 15/11/2026 | [13] Editor’s note | "ULA experienced an anomaly with the Vulcan rocket carrying Leo satellites, and the payload was lost" |
| Enterprise preview 11/2025, >150 vệ tinh | [9] | "With more than 150 satellites in orbit" |

### Giao tiếp giữa vệ tinh (OISL)
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| 100 Gbps, gần 1.000 km | [6] | "100 gigabits per second (Gbps) links over a distance of nearly 621 miles (1,000 kilometers)" |
| Cửa sổ thử ≥ 1 giờ | [6] | "entire test windows of an hour or more" |
| Khoảng cách tới 2.600 km | [6] | "distances of up to 1,616 miles (2,600 km)" |
| Vận tốc tương đối 25.000 km/h | [6] | "speeds of up to 15,534 miles per hour (25,000 km per hour)" |
| Nhanh hơn cáp quang ~30% | [6] | "approximately 30% faster" |
| Nhiều đầu cuối quang trên mỗi vệ tinh | [6] | "multiple optical terminals to connect many satellites at a time" |
| Thiết kế nội bộ | [6] | "designed fully in-house to optimize for speed, cost, and reliability" |
| Laser phục vụ đại dương, vùng cực | [10] | đoạn về laser links over oceans / polar routes |
| 41,4 vs 53,4 Tbps; ISL 20 Gbps là giả định | [14] slide 11–12 | "Amazon achieves the highest throughput at 53.4 Tbps", "Hypothesized values" |

### Giao tiếp vệ tinh – mặt đất
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Gateway, TT&C, mạng toàn cầu | [5] | "gateway antennas that securely send and receive customer data" |
| >300 gateway | [10] | "building more than 300 ground gateways" |
| >4.000 ăng-ten gateway (mô phỏng) | [14] slide 13 | "more than 4,000 gateway antennas" |
| Direct to AWS | [9] | "AWS Transit Gateway or AWS Direct Connect Gateway" |
| Yêu cầu thủ tục handover (bent-pipe/regenerative, chuẩn bị, thất bại, lossless) | [15] tr.8 | "it should handle handover preparation and failure while also supporting lossless handover" |
| Handover định kỳ khi người dùng đứng yên | **Suy luận của học viên** từ thời gian lượt bay ~3,5 phút (tự tính) và cửa sổ 30–120 s [7] | – |
| Doppler phụ thuộc băng tần, bù nhờ quỹ đạo dự đoán được | [15] tr.8 | "most of the Doppler shift and variation rate can be compensated" |
| Ngưỡng bù Doppler 480 kHz băng Ka | [15] bảng tr.17 | "less than 48 kHz for S band and 480 kHz for Ka band" |
| RTT LEO 30–50 ms | [15] tr.5 | "LEO-based satellite access with RTT of 30-50 ms" |
| Trễ thay đổi theo khoảng cách nghiêng | [15] tr.5, tr.8 | "propagation delay varies due to changes in satellite and user positions" |
| Suy hao mưa Ka 20–30 dB | [15] tr.8 | "typically between 20 and 30 dB in Ka band for 99.95% availability" |
| Cửa sổ liên lạc 30–120 giây (nguyên mẫu) | [7] | "Each contact window ranged from approximately 30-120 seconds" |
| Sự kiện thẳng hàng (in-line) – chia phổ | [1] cth.87, tr.12; đ.46 tr.17 | "The spectrum would be split for the duration of the in-line event" |
| Trễ 2,0–3,4 ms; Doppler ±340–565 kHz; lượt bay ~3,5 phút | **Học viên tự tính** (góc ngẩng 35°, h = 590–630 km): d = √((R+h)² − R²cos²ε) − R·sinε; f_D = (v_r/c)·f với v_r = v·(R/(R+h))·cosε | – |

### Thiết bị mặt đất
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Nano 7×7" 100 Mbps; Pro 11×11" 400 Mbps; Ultra 1 Gbps/400 Mbps | [5] | "a 7x7” model that delivers downlink speeds up to 100 Mbps" |
| Ultra song công, không bộ phận chuyển động | [9] | "The full-duplex phased array antenna provides download speeds of up to 1 Gbps" |
| Kích thước 19×30 inch (thiết kế 2023) | [8] | "The device measures 19 inches by 30 inches" |
| Mẫu standard < 11", < 5 pound, < 400 USD | [8] | "less than 11 inches square and 1 inch thick" |
| Mục tiêu chi phí < 500 USD | [8] | "costs less than $500 to build" |
| Prometheus = modem 5G + trạm gốc + backhaul | [8] | đoạn mô tả "Prometheus" |
| Ăng-ten hàng không 147×76×6,6 cm, 933 km/h | [10] | "(147 by 76 by 6.6 centimeters)", "933 kilometers per hour" |

### Hạn chế và đánh giá
| Nội dung | Nguồn – vị trí | Câu nguyên văn để tìm |
|---|---|---|
| Xin gia hạn 30/1/2026; 180 VT; dự kiến 700 VT (~21%) | [4] đ.8 & cth.28, tr.4 | "Amazon Leo reported that it had launched 180 satellites" |
| Nguyên nhân chậm (thiếu suất phóng, thời tiết…) | [4] đ.9, tr.4–5 | "launch provider delays and shortages of launch availability" |
| SpaceX phản đối | [4] đ.10, tr.5 | "SpaceX filed comments in opposition" |
| Mất ưu tiên phổ đến 30/3/2028 (hoặc 30/10/2027) | [4] đ.15, tr.7 | "will lose such priority status until the earlier of either" |
| Rủi ro va chạm 1/42 (0,5%), 1/21 (1%) | [2] đ.10–11, tr.3–4 | "about 1 in 42", "approximately 1 in 21" |
| Báo cáo bán niên về độ tin cậy thải bỏ | [2] đ.11 tr.4; đ.50 tr.12 | "We will require semi-annual reporting" |
| Điều kiện thiên văn (NSF, báo cáo hằng năm) | [2] đ.27 tr.9; đ.56 tr.13 | "darkening, deflecting light away from the Earth, attitude maneuvering" |
| 92% sáng hơn giới hạn IAU, cấp sao TB 6,28 | [16] tóm tắt, tr.1 | "92% exceeded the brightness limit recommended by the IAU" |
| Thông lượng mô phỏng, mức sử dụng vệ tinh | [14] slide 10–13 | bảng "Satellite utilization (%)" |
