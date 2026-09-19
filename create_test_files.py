"""
Script tự động sinh các file test dữ liệu lấy từ máy tính:
1. Thư mục test_files/datasets:
   - dataset_emails_standard_100.csv (100 mẫu chuẩn: 50 Ham / 50 Spam)
   - dataset_kaggle_sms_spam.csv     (80 mẫu định dạng Kaggle v1,v2)
   - dataset_uci_sms_collection.tsv  (70 mẫu định dạng UCI Tab-separated)
   - dataset_corporate_enron.csv     (60 mẫu định dạng Category,Message)
   - dataset_bilingual_vietnam.csv   (50 mẫu song ngữ Việt - Anh thực tế)
2. Thư mục test_files/single_emails:
   - 5 file Spam (.txt)
   - 5 file Ham (.txt)
3. Các file test đặt trực tiếp tại thư mục gốc để người dùng mở File Dialog là thấy ngay:
   - test_dataset_standard_100.csv
   - test_dataset_kaggle_format.csv
   - test_dataset_uci_format.tsv
   - test_dataset_vietnam_bilingual.csv
   - test_email_spam_1.txt
   - test_email_spam_2.txt
   - test_email_ham_1.txt
   - test_email_ham_2.txt
"""

import os
import shutil
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEST_DIR = os.path.join(BASE_DIR, "test_files")
DATASETS_DIR = os.path.join(TEST_DIR, "datasets")
SINGLE_EMAILS_DIR = os.path.join(TEST_DIR, "single_emails")

os.makedirs(DATASETS_DIR, exist_ok=True)
os.makedirs(SINGLE_EMAILS_DIR, exist_ok=True)

# =============================================================================
# 1. TẬP DỮ LIỆU CHUẨN 100 MẪU (dataset_emails_standard_100.csv)
# =============================================================================
ham_100 = [
    "Hi team, please find attached the weekly sprint meeting notes and updated backlog items.",
    "Can we reschedule our project sync from 2 PM to 3:30 PM this Thursday?",
    "Thank you for the quick code review on pull request 42. I will address all comments by EOD.",
    "Here is the finalized quarterly revenue forecast spreadsheet for the upcoming board meeting.",
    "Please remember to submit your monthly expense reimbursement reports by Friday 5 PM.",
    "Good morning everyone, all staging servers have been updated to version 2.4 smoothly.",
    "Are you free for lunch at 12:30 today near the cafeteria? Let us catch up.",
    "The client accepted our proposal with minor changes. Full signed contract is attached.",
    "Your flight booking confirmation for flight VN214 from Hanoi to Da Nang has been issued.",
    "Happy birthday! Wishing you a fantastic year full of health, success, and joy.",
    "I have uploaded the lecture slides and homework assignment 3 to the student portal.",
    "Do not forget our dentist appointment scheduled for tomorrow morning at 9 AM.",
    "Mom called earlier to ask if you are visiting home for dinner this weekend.",
    "We booked the badminton court for Saturday morning from 8 AM to 10 AM.",
    "I will be running 15 minutes late because of unexpected heavy traffic on the expressway.",
    "Please remember to buy milk, bread, and eggs on your way home from the supermarket.",
    "Your package has been successfully delivered and placed at the front reception desk.",
    "Let us reschedule our one-on-one meeting to next Monday morning.",
    "Here is the delicious traditional pasta recipe we talked about during lunch.",
    "I am working remotely today. Feel free to message me on Slack if anything urgent arises.",
    "Can we push the software delivery deadline by three days to complete regression testing?",
    "The conference tickets, itinerary, and hotel booking confirmation are attached.",
    "Good morning! Wishing you a very productive and rewarding work week ahead.",
    "Did you get a chance to read the company announcement regarding annual leave policy?",
    "The scheduled database maintenance is complete and all microservices are operational.",
    "Thank you for the wonderful dinner yesterday. Looking forward to our next gathering.",
    "Please let me know your interview availability for next Tuesday morning.",
    "Can someone help me debug this Python NoneType error in the authentication middleware?",
    "Where did you park the company car? I need the keys to meet a supplier.",
    "I have revised the technical documentation according to your recommendations.",
    "Please check your inbox for the Google Calendar invite to our annual team building trip.",
    "I left the machine learning textbook on your office desk.",
    "Let me know when the legal department approves the NDA terms.",
    "Please review the attached draft of the research paper before our conference submission.",
    "The lab computers have been re-imaged with Python 3.12 and CUDA toolkits.",
    "Hey, do you want to grab an espresso coffee before the 10 AM seminar?",
    "Could you send me the high-resolution vector logo of our department?",
    "The IT support team resolved the VPN connectivity issue on the sixth floor.",
    "Please approve my pull request so we can trigger the automated deployment pipeline.",
    "I will bring my laptop to the library so we can work together on the AI assignment.",
    "Can you share the recording of yesterday product design review workshop?",
    "The customer confirmed that their database import finished without any errors.",
    "Do not forget to charge your laptop before the client demonstration this afternoon.",
    "We need two more volunteers for the student hackathon registration desk this weekend.",
    "I checked the metrics and the API response latency dropped by 40% after cache optimization.",
    "Can you review slide 12 and 14 in the presentation deck? Added new benchmark graphs.",
    "The office will be closed next Monday due to the national public holiday.",
    "Thanks for recommending that machine learning tutorial, it clarified naive bayes completely.",
    "Let us grab lunch at the pho noodle restaurant across the campus today.",
    "Please send the final project invoice to the accounting department for payment."
]

spam_100 = [
    "WINNER! You have won $1,000,000 in the international cash sweepstake lottery! Call 1-800-555-0199 now!",
    "URGENT: Your Chase bank account has been suspended! Verify your credentials at http://chase-secure-verify.net",
    "Double your Bitcoin investment in just 24 hours guaranteed! Sign up now at http://free-crypto-profit.biz",
    "Congratulations! You were selected for a free brand new iPhone 15 Pro Max! Click here to claim your reward!",
    "Pre-approved instant cash loan up to $50,000 with 0% interest for 12 months! Apply online in 2 minutes!",
    "Exclusive clearance sale! 90% discount on luxury designer Rolex watches and Gucci bags today only!",
    "Work from home and earn $800 to $2,500 daily with zero prior experience! WhatsApp +12025550143 now!",
    "Your Netflix membership has expired! Update credit card payment information immediately to avoid interruption.",
    "Hot singles in your local area want to chat tonight! Send YES to 88990 to unlock private photos free!",
    "Customs Delivery Alert: Your package is held at depot. Pay $2.99 clearance fee at http://parcel-tracker.org",
    "Claim your free $500 Amazon Gift Card now! Survey takes only 2 minutes. Click http://giftcard-reward.xyz",
    "URGENT WIRE TRANSFER: I am Barrister David Williams, managing $12.5M unclaimed inheritance fund. Reply with ID.",
    "Special Casino Bonus! 200 free spins plus $1,000 deposit match at Royal Vegas Slots! Register today!",
    "Lose 15kg in 3 weeks with this miracle Japanese herbal diet pill! 50% discount for first 100 callers.",
    "Order cheap generic Viagra and Cialis online without doctor prescription! Fast discreet worldwide delivery.",
    "Final Warning: You have an unclaimed IRS tax refund of $3,450 waiting. Submit claim at http://irs-tax-refund.org",
    "Secret stock alert! Penny stock XYZ will skyrocket 600% tomorrow morning! Buy shares immediately!",
    "Act now! Eliminate all your credit card and mortgage debt with our federal relief scheme! Call 888-999-1234.",
    "Earn passive income taking short 5-minute surveys online! Guaranteed daily payouts via PayPal.",
    "Security Notice: Suspicious login from Moscow, Russia. Secure your PayPal account at http://paypal-alert.co",
    "Alert: Your Apple iCloud storage is 99% full! Upgrade for free today before your private photos are wiped!",
    "You have been chosen as our lucky loyalty customer! Win a $2,500 Walmart gift voucher by replying WIN.",
    "Refinance your mortgage at historic low rates! Save $1,200 every month. Fast online approval.",
    "Immediate action required: Unpaid toll fee of $4.50. Avoid court penalty by paying at http://toll-pay.org",
    "Guaranteed 500% ROI trading Forex and Gold with our automated AI robot! Join our exclusive VIP Telegram!",
    "FREE entry into our weekly £50,000 cash draw! Text LUCKY to 78899 immediately. Terms and conditions apply.",
    "Cheap airline tickets up to 80% off! Book business class flights to Europe and Asia at coach prices!",
    "Your package delivery failed because nobody was home. Reschedule delivery at http://dhl-express-notice.com",
    "Miracle anti-aging skin cream removes all wrinkles in 7 days! Trial bottle free for first 50 customers.",
    "Attention user: Your mailbox quota has exceeded 10GB. Verify your email password to prevent account closure.",
    "Get rich quick! This mom makes $15,000 per month working 1 hour a day from home. Read her shocking story!",
    "Congratulations! Your phone number won £750,000 in the UK Mobile Lottery. Email ukpromo@lottery.com",
    "Instantly boost your credit score by 150 points in 30 days! 100% legal credit repair secret revealed.",
    "Exclusive invitation: VIP Crypto Mastermind webinar tonight! Discover the next 1000x altcoin gem!",
    "Unclaimed funds notice: You have $4,820 waiting in an escrow account. Click http://escrow-claim.net to collect.",
    "Buy high quality replica sneakers Nike, Jordan, Yeezy at wholesale prices! Free shipping worldwide.",
    "Your auto insurance policy is expiring soon! Compare quotes and save up to $800 annually right now.",
    "URGENT: Suspicious wire transaction of $2,499 detected on your Wells Fargo account. Call 1-800-456-7890.",
    "Claim your complimentary luxury Caribbean cruise vacation for two! Call our promotion hotline today.",
    "Stop paying electric bills! Install solar panels with zero down payment and get $5,000 government rebate.",
    "Are you looking for casual dating? Meet local partners tonight! Browse verified profiles at http://date-now.biz",
    "You have 1 pending parcel waiting for customs clearance. Pay $1.50 handling charge: http://usps-depot.com",
    "Earn $50 per hour watching YouTube videos! No technical skills required. Sign up for free today!",
    "Notice: Your Facebook account has violated community standards. Appeal within 24 hours at http://fb-appeal.me",
    "Win a brand new Tesla Model 3! Enter your email address to spin the prize wheel right now!",
    "Wholesale CBD gummies and natural pain relief oil at 70% clearance sale! Click to shop now.",
    "Important message from Microsoft Security Team: Your PC is infected with trojan virus. Call support now!",
    "Guaranteed lottery winning numbers! Our proprietary math algorithm predicts the next jackpot numbers.",
    "Flash deal! Get 3 years of premium VPN protection for just $1.99 per month! 30-day money-back guarantee.",
    "Final reminder: Your $1,500 Target shopping spree voucher will expire at midnight tonight! Claim now!"
]

df_std = pd.DataFrame({
    "label": ["ham"] * 50 + ["spam"] * 50,
    "text": ham_100 + spam_100
}).sample(frac=1, random_state=42).reset_index(drop=True)

df_std.to_csv(os.path.join(DATASETS_DIR, "dataset_emails_standard_100.csv"), index=False, encoding="utf-8")
df_std.to_csv(os.path.join(BASE_DIR, "test_dataset_standard_100.csv"), index=False, encoding="utf-8")

# Kaggle format (v1, v2)
df_kaggle = pd.DataFrame({
    "v1": ["ham"] * 40 + ["spam"] * 40,
    "v2": (ham_100[:40] + spam_100[:40])
}).sample(frac=1, random_state=123).reset_index(drop=True)
df_kaggle.to_csv(os.path.join(DATASETS_DIR, "dataset_kaggle_sms_spam.csv"), index=False, encoding="utf-8")
df_kaggle.to_csv(os.path.join(BASE_DIR, "test_dataset_kaggle_format.csv"), index=False, encoding="utf-8")

# UCI format (TSV without headers)
df_uci = pd.DataFrame({
    "label": ["ham"] * 35 + ["spam"] * 35,
    "text": (ham_100[15:50] + spam_100[15:50])
}).sample(frac=1, random_state=999).reset_index(drop=True)
df_uci.to_csv(os.path.join(DATASETS_DIR, "dataset_uci_sms_collection.tsv"), sep="\t", header=False, index=False, encoding="utf-8")
df_uci.to_csv(os.path.join(BASE_DIR, "test_dataset_uci_format.tsv"), sep="\t", header=False, index=False, encoding="utf-8")

# Corporate Enron format (Category, Message)
corporate_ham = [
    "Please find attached the Q3 financial audit report and variance analysis for executive committee.",
    "The engineering team has scheduled maintenance on production Kafka cluster at 11 PM tonight.",
    "Can you prepare the slides for tomorrow client governance meeting regarding cloud migration?",
    "We have reviewed the revised vendor agreement and legal team has granted final approval.",
    "Please confirm your attendance for the quarterly all-hands strategy meeting next Wednesday.",
    "The attached spreadsheet details our department operating expenses compared against Q2 budget.",
    "IT has deployed a security patch to all corporate laptops. Please reboot at earliest convenience.",
    "Could you review technical architecture diagram for payment microservice before deployment?",
    "HR will host an information session on the new employee healthcare benefits package this Thursday.",
    "The client has signed scope of work document. We can begin onboarding developers on Monday.",
    "Please submit your performance self-evaluation before the deadline next Friday afternoon.",
    "Attached is the weekly status report outlining deliverables completed in sprint 18.",
    "We noticed a slight increase in database CPU utilization during peak load test yesterday.",
    "Please coordinate with logistics vendor to ensure all conference booths are delivered on time.",
    "The marketing team launched the new B2B product landing page with positive initial feedback.",
    "Please find attached the minutes of the board of directors meeting held on September 1st.",
    "Can someone review the API endpoint rate limiting policy before we publish documentation?",
    "The facilities team will perform annual fire alarm testing tomorrow between 10 AM and 11 AM.",
    "Thank you for leading the client presentation today. Feedback from stakeholders was positive.",
    "Please update Jira tickets with remaining story points before sprint review tomorrow.",
    "The internal code security scan detected no high severity vulnerabilities in release build.",
    "Please approve purchase order for 20 new developer workstations and dual monitors.",
    "We have scheduled post-mortem review meeting on Friday to analyze recent service outage.",
    "The legal department requested additional clarifications regarding clause 5 in contract.",
    "All quarterly KPI metrics have been compiled and sent to the chief operating officer.",
    "Please verify database backups are running properly on disaster recovery server.",
    "The company annual hackathon registration is now open for all engineering and product teams.",
    "Can you provide updated timeline estimate for mobile app authentication overhaul?",
    "The customer success team reported a 95% satisfaction rating for the past quarter.",
    "Please remember to lock your workstation screen whenever stepping away from your desk."
]

corporate_spam = [
    "URGENT: Corporate wire transfer request of $48,500 required today. Reply with authorization code.",
    "IT Helpdesk Alert: Your Microsoft Office 365 password expires in 2 hours. Keep password at http://corp-auth.biz",
    "CEO Request: In board meeting right now. Purchase 5 Apple gift cards of $200 each and email codes now.",
    "Payroll Department: Direct deposit banking information could not be verified. Update at http://payroll-portal.org",
    "Security Notification: Unusual sign-in activity detected on enterprise account. Confirm at http://login-secure.info",
    "Invoice #98241 Overdue: Review attached macro document to process payment immediately.",
    "HR Notification: Mandatory workplace harassment training. Log in with SSO credentials at http://hr-training.me",
    "Confidential Acquisition: Exclusive pre-IPO investment opportunity for accredited corporate executives.",
    "Employee Bonus Scheme: Claim your $1,500 mid-year performance bonus subsidy by submitting banking details.",
    "Suspicious payment of $12,400 initiated from your account. Call corporate security immediately if unauthorized.",
    "Final reminder: Cloud mailbox is 99.8% full. Increase quota for free by verifying corporate credentials.",
    "Vendor payment update: Bank details changed. Send all upcoming contract wire transfers to our new account.",
    "Congratulations! Selected Corporate Executive of the Year. Claim crystal trophy and luxury watch today.",
    "Urgent compliance audit: Download and run attached security scanner to avoid regulatory fines.",
    "Important benefits notice: Update social security number and dependent tax ID on external benefits portal.",
    "Exclusive invitation: Attend Global Corporate Leadership Summit in Dubai with all expenses paid! Register now.",
    "Company laptop flagged for pirated software. Pay $199 license verification fee to avoid disciplinary action.",
    "Urgent memo from Board of Directors: Sign confidential severance settlement agreement attached immediately.",
    "Save up to 70% on corporate business travel and first class airline tickets! Book through executive portal.",
    "Phishing Simulation: Click this link to claim free corporate Starbucks gift card for employee appreciation.",
    "URGENT: Wire transfer hold notification from Federal Reserve. Submit routing number to release funds.",
    "Exclusive corporate discount: Order bulk pharmaceutical and health products with discount code VIP90.",
    "Corporate credit card temporarily locked due to international transactions. Unlock at http://amex-unlock.co",
    "Legal Subpoena Notice: You are named as witness in case #4912. Download attached court summons document.",
    "Tax Compliance Department: Unfiled W-2 forms detected. Submit employee information to avoid penalties.",
    "Earn 200% annual returns investing company treasury reserve funds in automated cryptocurrency yield farming.",
    "Urgent password expiration: Re-authenticate corporate VPN credentials to maintain access to internal networks.",
    "Your order #78291 from Amazon Business has shipped. Click here to track your $1,899 MacBook shipment.",
    "Executive luxury club membership: Free golf club pass and private jet charter consultation for managers.",
    "Warning: Unsolicited attempts to access enterprise email server. Verify root credentials at http://server-verify.org"
]

df_corp = pd.DataFrame({
    "Category": ["ham"] * 30 + ["spam"] * 30,
    "Message": corporate_ham + corporate_spam
}).sample(frac=1, random_state=42).reset_index(drop=True)
df_corp.to_csv(os.path.join(DATASETS_DIR, "dataset_corporate_enron.csv"), index=False, encoding="utf-8")
df_corp.to_csv(os.path.join(BASE_DIR, "test_dataset_corporate_enron.csv"), index=False, encoding="utf-8")

# Bilingual Vietnam format (label, text)
vn_ham = [
    "Thong bao: Quy khach da nhan duoc 15,000,000 VND tu CONG TY CONG NGHE. So du tai khoan la 28,500,000 VND.",
    "Ma xac thuc OTP cua ban la 839201. Ma nay co hieu luc trong 3 phut. Khong chia se ma OTP cho bat ky ai.",
    "Don hang SPX92819 cua ban da duoc giao thanh cong. Cam on ban da mua sam tai Shopee!",
    "Kinh gui anh/chi, phong Nhan su xin gui thu moi phong van vi tri AI Engineer vao 9h30 sang thu Nam tuan nay.",
    "Thong bao tu truong: Lich thi ket thuc hoc phan Tri tue Nhan tao se dien ra vao ngay 15/10 tai phong A2-301.",
    "Chuc mung sinh nhat ban! Highlands Coffee tang ban 01 voucher giam gia 50% ap dung toan he thong.",
    "Tai khoan VCB cua quy khach da thanh toan 250,000 VND tien dien thang 9. Ma khach hang: PA01HN12345.",
    "Em da gui bao cao tien do du an va slide thuyet trinh qua email, nho anh xem qua va gop y giup em voi a.",
    "Can bo huong dan thong bao nop de cuong bai tap lon mon hoc truoc 17h ngay thu Sau.",
    "Xe cua ban da duoc tiep nhan bao duong tai Honda My Dinh. Du kien ban giao luc 16h30 chieu nay.",
    "Your Grab ride has arrived at 124 Hoang Quoc Viet. Driver Nguyen Van A, license plate 29A-888.99.",
    "Lop truong thong bao ca lop tap trung tai hoi truong C2 vao sang thu Bay de nghe pho bien thuc tap.",
    "Quy khach da dang ky thanh cong goi cuoc 4G 120GB/thang cua Viettel. Cu phap kiem tra: KTTK gui 191.",
    "Kinh gui quy cu dan, ban quan ly toa nha se tien hanh bao tri thang may tu 13h30 den 15h00 ngay mai.",
    "Bac si nha khoa nhac lich hen kiem tra rang cua ban vao luc 8h30 sang Chu Nhat tuan nay.",
    "Hien tai minh dang tren duong ve, khoang 15 phut nua se co mat o cong truong, ban cho minh chut nhe.",
    "Don hang bep tu Sunhouse cua ban dang tren duong giao. Shipper se lien he qua so dien thoai truoc khi den.",
    "Phong Dao tao thong bao ke hoach dang ky tin chi hoc ky 2 se mo tu 8h00 ngay 01/11 tren cong thong tin.",
    "Cam on quy khach da su dung Vietnam Airlines. Chuyen bay VN158 da ha canh an toan tai San bay Noi Bai.",
    "Nho ban kiem tra giup minh doan code Python tinh ma tran nham lan, hinh nhu co mot test case bi sai.",
    "Thong bao bao duong dinh ky may chu may tinh phong lab AI tu 22h dem nay den 4h sang mai.",
    "Lich hen gap khach hang du an chuyen doi so da duoc xac nhan vao 14h00 chieu mai tai cafe Trung Nguyen.",
    "Thu vien thong bao cuon sach Pattern Recognition and Machine Learning ban dat truoc hien da co san.",
    "Quy khach da thanh toan thanh cong 180,000 VND goi xem phim Netflix Premium thang nay.",
    "Ban be ru toi nay 7h di da bong san Cong Vien Cau Giay, anh em nho den dung gio nhe."
]

vn_spam = [
    "CHUC MUNG! Thue bao cua ban da trung thuong xe may Honda SH 150i. Goi ngay 19001234 de lam thu tuc nhan thuong!",
    "Ngan hang ho tro VAY VON TIEU DUNG tu 20 trieu den 100 trieu, lai suat 0.6%/thang khong the chap. Soan VAY gui 0987654321!",
    "Canh bao: Tai khoan ngan hang cua ban co giao dich bat thuong 15,000,000 VND. Dang nhap ngay tai http://vcb-verify.online de huy!",
    "DU AN DAT NEN VEN BIEN DA NANG - Phan lo so do rieng, gia tu 500 trieu/lo, cam ket loi nhuan 30%/nam. LH 0912345678!",
    "CO HOI DAU TU TIEN AO X100 TAI KHOAN! Bot AI tu dong trade Crypto va Forex loi nhuan 5%/ngay. Tham gia nhom VIP Zalo!",
    "Thong bao: Don hang cua ban bi giu tai buu dien vi thieu thue 35,000 VND. Nhap ma OTP tai http://buudien-vnpost.com de nhan!",
    "Kiem tien online tai nha don gian! Xem video TikTok thu nhap 300k - 800k moi ngay, tra tien qua ATM. Nhan tin Zalo!",
    "SIM SO DEP PHONG THUY - Tam hoa, tu quy, than tai gia chi tu 299k. Bao ship toan quoc. Nhan tin ngay de chon so!",
    "Canh bao an ninh: Mat khau email sap het han. Vui long xac nhan tai http://mail-login-security.net de khong bi khoa hop thu!",
    "Ban da duoc chon nhan noi chien khong dau tri gia 2,500,000 VND mien phi. Bam http://qua-trian.vip de nhan!",
    "Song bac truc tuyen uy tin so 1 chau A! Tang ngay 200k vao tai khoan cho thanh vien moi, rut tien 30 giay. Dang ky ngay!",
    "Giam can than toc 7kg trong 10 ngay khong an kieng, an toan tuyet doi tu thao duoc Nhat Ban. Giam 50% hom nay!",
    "Thong bao nop phat nguoi vi pham giao thong: Bien so 29A-xxxx chay qua toc do. Xem hinh anh tai http://csgt-phatnguoi.org",
    "Tuyen mau nhi chup anh thoi trang cho be, cat-xe tu 2 trieu/buoi, khong thu bat ky chi phi nao. Dang ky qua Zalo!",
    "RUT TIEN MAT THE TIN DUNG phi sieu re chi 1.2%, mien lai 45 ngay, dao han the tan noi 24/7. LH 0909999888!",
    "Khach hang may man! So dien thoai cua ban da trung phieu mua hang 10,000,000 VND tai Dien May Xanh. Soan NHAN gui 8788!",
    "Hack diem thi dai hoc, nang diem IELTS 8.0 bao chuan chi can coc 30%. Cam ket bao mat. Nhan tin Telegram!",
    "Mua dien thoai iPhone 15 Pro Max chinh hang gia xa kho chi 4,990,000 VND. So luong co han chi con 10 may!",
    "Khoa tai khoan Facebook vinh vien trong 24 gio vi vi pham ban quyen. Khang nghi ngay tai http://meta-appeals.com",
    "Goi bao hiem suc khoe den bu len den 5 ty dong, tang goi kham suc khoe mien phi tai benh vien quoc te. Goi ngay!",
    "Hoc vien chung khoan tang ma co phieu tiem nang tang tran 5 phien lien tiep. Tham gia room Zalo mien phi!",
    "Dich vu tham tu tu theo doi dieu tra ngoai tinh, dinh vi so dien thoai chinh xac 100%. Bao mat tuyet doi.",
    "Khach hang than thiet: Tai khoan cua ban co 50,000 diem thuong sap het han. Doi lay Galaxy tai http://diemthuong-viettel.com",
    "Dong ho Thuy Sy Rolex xa kho thanh ly giam gia soc 95%, gia chi 399k tang kem hop da sang trong. Dat hang ngay!",
    "Canh bao: Ban co buu pham chua nhan chua tai lieu mat tu Vien Kiem Sat. Bam phim 9 de ket noi voi dieu tra vien!"
]

df_vn = pd.DataFrame({
    "label": ["ham"] * 25 + ["spam"] * 25,
    "text": vn_ham + vn_spam
}).sample(frac=1, random_state=777).reset_index(drop=True)
df_vn.to_csv(os.path.join(DATASETS_DIR, "dataset_bilingual_vietnam.csv"), index=False, encoding="utf-8")
df_vn.to_csv(os.path.join(BASE_DIR, "test_dataset_vietnam_bilingual.csv"), index=False, encoding="utf-8")

# Single email files (.txt)
single_files = {
    "spam_trung_thuong_xo_so.txt": (
        "Subject: CONGRATULATIONS! You Won $1,000,000 Cash In International Lottery!\n"
        "From: claims@international-lottery-awards.com\n"
        "To: victim@example.com\n\n"
        "WINNER! We are delighted to inform you that your email address was selected as the lucky winner\n"
        "of $1,000,000 USD in our annual international cash sweepstakes draw!\n\n"
        "To claim your cash prize, call our claims department at 1-800-555-0199 or reply with your\n"
        "full name, telephone number, and bank account details immediately.\n"
        "Urgent action required within 48 hours to avoid prize forfeiture!\n"
    ),
    "spam_khoa_tai_khoan_ngan_hang.txt": (
        "Subject: URGENT SECURITY ALERT: Your Online Banking Access Has Been Suspended!\n"
        "From: security@chase-secure-verify.net\n"
        "To: user@example.com\n\n"
        "Dear Customer,\n\n"
        "We detected multiple unauthorized login attempts to your bank account from an unknown IP address.\n"
        "For your security, your account access and debit card have been temporarily locked.\n\n"
        "To restore full access, you must verify your identity immediately at:\n"
        "http://chase-secure-verify.net/restore-access\n\n"
        "Failure to verify within 24 hours will result in permanent account closure.\n"
    ),
    "spam_dau_tu_tien_ao_crypto.txt": (
        "Subject: Exclusive VIP Invitation: Guaranteed 500% ROI in 24 Hours with AI Crypto Bot!\n"
        "From: profit@crypto-wealth-multiplier.biz\n"
        "To: investor@example.com\n\n"
        "DOUBLE YOUR BITCOIN AND ETHEREUM GUARANTEED!\n\n"
        "Our proprietary high-frequency AI algorithmic trading bot delivers 100% risk-free returns.\n"
        "Deposit as little as $250 today and withdraw $1,250 tomorrow directly to your crypto wallet!\n\n"
        "Sign up now with promo code FREEBONUS: http://free-crypto-profit.biz\n"
        "Over 10,000 investors are already earning daily passive income!\n"
    ),
    "spam_viec_lam_online_1500usd.txt": (
        "Subject: Work From Home Opportunity: Earn $800 to $1,500 Daily - No Experience Needed!\n"
        "From: recruitment@global-remote-careers.org\n"
        "To: applicant@example.com\n\n"
        "Hello!\n\n"
        "We are hiring remote part-time and full-time assistants to process online orders.\n"
        "- Flexible working hours: 1-2 hours per day.\n"
        "- Daily payouts via PayPal, Bank Wire, or USDT.\n"
        "- Average income: $500 - $1,500/day.\n\n"
        "Send a message to our hiring manager via WhatsApp: +1 (202) 555-0143 to start immediately!\n"
    ),
    "spam_vay_tien_nhanh_lai_suat_0.txt": (
        "Subject: DUYET VAY TIEN NHANH 50 TRIEU - LAI SUAT 0% TRONG 6 THANG DAU!\n"
        "From: hotrovay@nganhang-tieudung-online.vn\n"
        "To: khachhang@example.com\n\n"
        "Kinh gui Quy khach,\n\n"
        "He thong ho tro tai chinh phe duyet khoan vay tieu dung len toi 50,000,000 VND danh cho thue bao cua ban.\n"
        "- Khong can the chap tai san, khong tham dinh nguoi than.\n"
        "- Giai ngan sieu toc ve tai khoan ngan hang trong 15 phut.\n"
        "- Lai suat uu dai dac biet 0% trong 6 thang dau tien.\n\n"
        "Bam vao link sau de nhan tien ngay: http://vaytien-sieutoc.online\n"
    ),
    "ham_bien_ban_hop_du_an.txt": (
        "Subject: Project Sprint 24 Sync - Meeting Minutes & Next Steps\n"
        "From: Sarah Jenkins <sarah.jenkins@company.com>\n"
        "To: Dev Team <dev-team@company.com>\n\n"
        "Hi Team,\n\n"
        "Thank you for attending today project sync meeting. Here is a summary of discussion points and action items:\n\n"
        "1. Sprint 24 Progress: 85% of story points completed on schedule.\n"
        "2. Naive Bayes Classifier: Successfully completed model benchmarking with 100% agreement against Scikit-Learn.\n"
        "3. Action Items:\n"
        "   - Mike: Complete Docker container packaging by Wednesday afternoon.\n"
        "   - Alex: Prepare slide deck and user guide for client review meeting.\n"
        "   - Sarah: Coordinate staging deployment scheduled for Thursday 8 PM.\n\n"
        "Let me know if anyone has questions or needs additional assistance.\n\n"
        "Best regards,\n"
        "Sarah Jenkins\n"
        "Project Manager\n"
    ),
    "ham_xac_nhan_ve_may_bay.txt": (
        "Subject: E-Ticket Confirmation: Hanoi (HAN) to Da Nang (DAD) - Flight VN158\n"
        "From: reservation@vietnamairlines.com\n"
        "To: nguyenvana@example.com\n\n"
        "Dear Mr. Nguyen Van A,\n\n"
        "Thank you for booking with Vietnam Airlines. Your electronic ticket confirmation details are as follows:\n\n"
        "- Booking Reference (PNR): VN-89421A\n"
        "- Passenger: NGUYEN VAN A\n"
        "- Flight: VN158\n"
        "- Departure: Noi Bai International Airport (HAN), Terminal 1 - 08:30 AM, 15 Oct\n"
        "- Arrival: Da Nang International Airport (DAD) - 09:50 AM, 15 Oct\n"
        "- Seat: 14A (Window)\n"
        "- Baggage Allowance: 23kg checked baggage + 12kg carry-on\n\n"
        "Online check-in opens 24 hours prior to departure at https://www.vietnamairlines.com.\n\n"
        "Have a pleasant flight!\n"
    ),
    "ham_loi_chuc_sinh_nhat.txt": (
        "Subject: Happy Birthday from the Engineering Team!\n"
        "From: David Miller <david.miller@techcorp.com>\n"
        "To: Quyet Nguyen <quyet.nguyen@techcorp.com>\n\n"
        "Happy Birthday Quyet!\n\n"
        "Wishing you a fantastic birthday and a wonderful year ahead filled with good health, happiness,\n"
        "and great achievements in your machine learning projects.\n\n"
        "We got a birthday cake in the 4th-floor pantry, so make sure to drop by around 3:30 PM\n"
        "to celebrate with everyone!\n\n"
        "Cheers,\n"
        "David and the Engineering Team\n"
    ),
    "ham_ho_tro_khach_hang_ticket.txt": (
        "Subject: [Support Ticket #49281] Issue Resolved: Database Connection Timeout\n"
        "From: support@cloud-platform.io\n"
        "To: customer@enterprise.com\n\n"
        "Hello Customer Support,\n\n"
        "We are pleased to inform you that our site reliability engineering team has resolved the database connection\n"
        "timeout issue reported on your PostgreSQL replica cluster.\n\n"
        "The connection pool maximum limits were adjusted and query latency has normalized to under 15ms.\n"
        "Please verify your application service status and let us know if any further issues occur.\n\n"
        "Thank you for your patience and for choosing Cloud Platform.\n\n"
        "Best regards,\n"
        "Technical Support Team\n"
    ),
    "ham_thong_bao_hoc_phi_lich_thi.txt": (
        "Subject: Thong Bao Lich Thi Hoc Phan Tri Tue Nhan Tao Hoc Ky 1\n"
        "From: phongdaotao@university.edu.vn\n"
        "To: sinhvien@university.edu.vn\n\n"
        "Kinh gui cac ban sinh vien,\n\n"
        "Phong Dao tao xin thong bao lich thi ket thuc hoc phan mon Tri tue Nhan tao nhu sau:\n"
        "- Thoi gian: 08:00 sang Thu Hai, ngay 20 thang 10\n"
        "- Dia diem: Phong may A2-402, Nha A2\n"
        "- Hinh thuc thi: Thuc hanh tren may tinh va van dap do an\n\n"
        "Yeu cau sinh vien mang theo the sinh vien va co mat truoc gio thi 15 phut.\n"
        "Chúc các bạn ôn tập tốt và đạt kết quả cao trong kỳ thi!\n\n"
        "Phòng Đào Tạo\n"
    )
}

for fname, content in single_files.items():
    with open(os.path.join(SINGLE_EMAILS_DIR, fname), "w", encoding="utf-8") as f:
        f.write(content)

shutil.copy(os.path.join(SINGLE_EMAILS_DIR, "spam_trung_thuong_xo_so.txt"), os.path.join(BASE_DIR, "test_email_spam_1.txt"))
shutil.copy(os.path.join(SINGLE_EMAILS_DIR, "spam_khoa_tai_khoan_ngan_hang.txt"), os.path.join(BASE_DIR, "test_email_spam_2.txt"))
shutil.copy(os.path.join(SINGLE_EMAILS_DIR, "ham_bien_ban_hop_du_an.txt"), os.path.join(BASE_DIR, "test_email_ham_1.txt"))
shutil.copy(os.path.join(SINGLE_EMAILS_DIR, "ham_xac_nhan_ve_may_bay.txt"), os.path.join(BASE_DIR, "test_email_ham_2.txt"))

readme_content = """=============================================================================
HƯỚNG DẪN SỬ DỤNG CÁC FILE TEST ĐỂ KIỂM THỬ TỪ MÁY TÍNH (LAPTOP)
Học phần: Trí tuệ Nhân tạo | Phân loại thư rác (Multinomial Naive Bayes)
=============================================================================

Các file test được tổ chức sẵn tại:
1. Thư mục: test_files/datasets/ (Dành cho Nạp tập dữ liệu & Huấn luyện lại mô hình)
   - dataset_emails_standard_100.csv  : 100 mẫu email chuẩn (50 Ham / 50 Spam).
   - dataset_kaggle_sms_spam.csv      : 80 mẫu chuẩn cấu trúc Kaggle (cột v1, v2).
   - dataset_uci_sms_collection.tsv   : 70 mẫu phân tách bằng dấu Tab (TSV) chuẩn UCI.
   - dataset_corporate_enron.csv      : 60 mẫu email doanh nghiệp (cột Category, Message).
   - dataset_bilingual_vietnam.csv    : 50 mẫu song ngữ Việt - Anh thực tế (Vietcombank, Shopee...).

2. Thư mục: test_files/single_emails/ (Dành cho thử nghiệm phân loại từng Email .txt)
   - spam_trung_thuong_xo_so.txt        : Email lừa đảo trúng thưởng $1,000,000
   - spam_khoa_tai_khoan_ngan_hang.txt: Email phishing ngân hàng Chase
   - spam_dau_tu_tien_ao_crypto.txt   : Email spam đầu tư Bitcoin lợi nhuận 500%
   - spam_viec_lam_online_1500usd.txt : Email tuyển dụng việc làm tại nhà lừa đảo
   - spam_vay_tien_nhanh_lai_suat_0.txt: Tin nhắn rác mời vay tiền online
   - ham_bien_ban_hop_du_an.txt       : Biên bản họp dự án sprint phần mềm
   - ham_xac_nhan_ve_may_bay.txt      : Xác nhận đặt vé máy bay Vietnam Airlines
   - ham_loi_chuc_sinh_nhat.txt       : Lời chúc sinh nhật đồng nghiệp
   - ham_ho_tro_khach_hang_ticket.txt : Thư phản hồi hỗ trợ kỹ thuật dịch vụ Cloud
   - ham_thong_bao_hoc_phi_lich_thi.txt: Thông báo lịch thi từ trường đại học

3. Các file copy nhanh ngay tại thư mục gốc của dự án:
   - test_dataset_standard_100.csv
   - test_dataset_kaggle_format.csv
   - test_dataset_uci_format.tsv
   - test_dataset_vietnam_bilingual.csv
   - test_email_spam_1.txt
   - test_email_spam_2.txt
   - test_email_ham_1.txt
   - test_email_ham_2.txt

-----------------------------------------------------------------------------
CÁCH SỬ DỤNG TRÊN GIAO DIỆN DESKTOP GUI (gui_app.py):
- Nạp Dataset: Bấm nút "📂 Chọn File Từ Laptop" ở góc phải phía trên (hoặc ở Tab 3),
  chọn bất kỳ file CSV/TSV nào ở trên để nạp và xem đánh giá đối chứng.
- Phân loại trực tiếp: Mở Tab 1, bấm "📂 Nạp File .txt", chọn file test email
  như 'test_email_spam_1.txt' để xem kết quả phân loại và các từ khóa giải thích!

CÁCH SỬ DỤNG TRÊN GIAO DIỆN WEB (run_app.py):
- Nạp Dataset: Ở thanh điều hướng trên cùng, bấm "📂 Chọn File Từ Laptop",
  chọn file CSV/TSV từ máy tính.
- Phân loại trực tiếp: Bấm "📂 Chọn file .txt từ máy" hoặc kéo thả file vào khung nhập liệu.
=============================================================================
"""

with open(os.path.join(TEST_DIR, "README_HUONG_DAN_TEST.txt"), "w", encoding="utf-8") as f:
    f.write(readme_content)

with open(os.path.join(BASE_DIR, "README_HUONG_DAN_TEST.txt"), "w", encoding="utf-8") as f:
    f.write(readme_content)

print("[SUCCESS] Tất cả file test đã được tạo thành công!")
