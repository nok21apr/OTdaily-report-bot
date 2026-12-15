require('dotenv').config();
const puppeteer = require('puppeteer');
const nodemailer = require('nodemailer');
const fs = require('fs');
const path = require('path');
const xlsx = require('xlsx');

// --- ตั้งค่าต่างๆ ---
const EMAIL_CONFIG = {
    user: process.env.GMAIL_USER,
    pass: process.env.GMAIL_PASS,
    to:   process.env.EMAIL_TO,
    subject: 'Daily Overtime Report (CSV)',
    text: 'Attached is the requested report in CSV UTF-8 format.'
};

const WEB_CONFIG = {
    user: process.env.WEB_USER, 
    pass: process.env.WEB_PASS
};

(async () => {
    const downloadPath = path.resolve(__dirname, 'downloads');
    
    // ตรวจสอบค่า Config
    if (!WEB_CONFIG.user || !WEB_CONFIG.pass) {
        console.error('❌ Error: Secrets incomplete. Please check .env file.');
        process.exit(1);
    }
    
    // เคลียร์ไฟล์เก่า
    if (fs.existsSync(downloadPath)) fs.rmSync(downloadPath, { recursive: true, force: true });
    fs.mkdirSync(downloadPath);

    // [CONFIG] เพิ่ม Timeout และปิด Popup Blocker เพื่อไม่ให้บล็อก Tab รายงานหลัง PostBack
    const browser = await puppeteer.launch({
        headless: "new",
        protocolTimeout: 300000, 
        args: [
            '--no-sandbox',
            '--disable-setuid-sandbox',
            '--disable-popup-blocking',
            '--lang=th-TH'
        ]
    });

    let page = await browser.newPage();

    // ดักจับ Error ที่ซ่อนอยู่ในหน้าเว็บ
    page.on('console', msg => {
        if (msg.type() === 'error') console.log('🔴 WEB CONSOLE ERROR:', msg.text());
    });
    page.on('requestfailed', request => {
        console.log('🟠 NETWORK FAILED:', request.url(), request.failure()?.errorText);
    });

    // ฟังก์ชั่นช่วยถ่ายรูป Debug
    const takeSnap = async (name) => {
        try {
            if (page && !page.isClosed()) await page.screenshot({ path: name, fullPage: true });
        } catch(e) {}
    };

    try {
        await page.emulateTimezone('Asia/Bangkok');
        await page.setViewport({ width: 928, height: 791 }); 

        const client = await page.target().createCDPSession();
        await client.send('Page.setDownloadBehavior', {
            behavior: 'allow',
            downloadPath: downloadPath
        });

        console.log('🚀 Starting process...');

        // ---------------------------------------------------------
        // Step 1: Login Process
        // ---------------------------------------------------------
        console.log('🔑 Step 1.1: Opening Login Page...');
        await page.goto('https://leave.ttkasia.co.th/Login/Login.aspx', { waitUntil: 'networkidle2', timeout: 60000 });
        await takeSnap('01_login_page_loaded.png');

        await page.waitForSelector('#txtUsername', { visible: true });
        await page.type('#txtUsername', WEB_CONFIG.user.trim(), { delay: 50 });
        await page.type('#txtPassword', WEB_CONFIG.pass.trim(), { delay: 50 });
        await takeSnap('01_login_filled.png');

        console.log('🔑 Step 1.2: Submitting Login...');
        await Promise.all([
            page.waitForNavigation({ waitUntil: 'networkidle2', timeout: 60000 }),
            page.keyboard.press('Enter')
        ]);
        console.log('   Current URL after login:', page.url());
        await takeSnap('02_after_login.png');

        // ---------------------------------------------------------
        // Step 2: Navigation to Report Page
        // ---------------------------------------------------------
        const imgLeaveSelector = '#ctl00_ContentPlaceHolder1_imgLeave';
        if (await page.$(imgLeaveSelector)) {
            await Promise.all([
                page.waitForNavigation({ waitUntil: 'networkidle2' }),
                page.click(imgLeaveSelector)
            ]);
            await takeSnap('02_after_imgLeave.png');
        }

        const parentMenuSelector = '#ctl00_Report_Menu > a';
        await page.waitForSelector(parentMenuSelector, { visible: true, timeout: 30000 });
        await page.click(parentMenuSelector);
        await new Promise(r => setTimeout(r, 1000));

        const subMenuSelector = '#ctl00_Report_Menu > ul a'; 
        await page.waitForSelector(subMenuSelector, { visible: true });
        await Promise.all([
            page.waitForNavigation({ waitUntil: 'networkidle2' }),
            page.click(subMenuSelector)
        ]);

        console.log('   Current URL at Report:', page.url());
        await takeSnap('03_arrived_report.png');

        // ---------------------------------------------------------
        // 3. Fill Form
        // ---------------------------------------------------------
        console.log('📝 Filling form...');
        
        // --- 3.1 Select Doctype = "เอกสารขออนุมัติล่วงเวลา" ---
        const ddlDoctype = '#ctl00_ContentPlaceHolder1_ddlDoctype';
        await page.waitForSelector(ddlDoctype);
        
        await page.evaluate((selector, textToFind) => {
            const select = document.querySelector(selector);
            const options = Array.from(select.options);
            const optionToSelect = options.find(item => item.text.trim() === textToFind || item.text.includes(textToFind));
            if (optionToSelect) {
                select.value = optionToSelect.value;
                select.dispatchEvent(new Event('change', { bubbles: true }));
            }
        }, ddlDoctype, "เอกสารขออนุมัติล่วงเวลา");
        
        await new Promise(r => setTimeout(r, 1500));

        // --- 3.2 Select OT = "รายงานรายละเอียดขออนุมัติใบโอทีของพนักงาน" ---
        const ddlOt = '#ctl00_ContentPlaceHolder1_ddlOt';
        if (await page.$(ddlOt)) {
            console.log('   3.2 Action: Selecting OT report by label...');
            
            await page.evaluate((selector, textToFind) => {
                const select = document.querySelector(selector);
                const options = Array.from(select.options);
                const optionToSelect = options.find(item => item.text.trim() === textToFind || item.text.includes(textToFind));
                if (optionToSelect) {
                    select.value = optionToSelect.value;
                    select.dispatchEvent(new Event('change', { bubbles: true }));
                }
            }, ddlOt, "รายงานรายละเอียดขออนุมัติใบโอทีของพนักงาน");
            
            await new Promise(r => setTimeout(r, 1500));
        }

        // --- 3.3 & 3.4 คำนวณวันที่เป็นปี พ.ศ. (DD/MM/BBBB) และอัปเดตผ่าน jQuery Datepicker ---
        const now = new Date();
        const dd = String(now.getDate()).padStart(2, '0');
        const mm = String(now.getMonth() + 1).padStart(2, '0');
        const yyyyTH = now.getFullYear() + 543; // แปลง 2026 -> 2569

        const fromDateStr = `01/${mm}/${yyyyTH}`;
        const toDateStr = `${dd}/${mm}/${yyyyTH}`;

        console.log(`   Setting dates via Datepicker: ${fromDateStr} to ${toDateStr}`);
        await page.evaluate((fromVal, toVal) => {
            const fromSelector = '#ctl00_ContentPlaceHolder1_txtFromDate';
            const toSelector = '#ctl00_ContentPlaceHolder1_txtToDate';

            // อัปเดตผ่าน jQuery UI Datepicker (hasDatepicker)
            if (window.jQuery) {
                window.jQuery(fromSelector).datepicker('setDate', fromVal);
                window.jQuery(toSelector).datepicker('setDate', toVal);
            }

            // อัปเดตค่าใน input และยิง event change ควบคู่กัน
            const fromEl = document.querySelector(fromSelector);
            const toEl = document.querySelector(toSelector);
            if (fromEl) {
                fromEl.value = fromVal;
                fromEl.dispatchEvent(new Event('change', { bubbles: true }));
            }
            if (toEl) {
                toEl.value = toVal;
                toEl.dispatchEvent(new Event('change', { bubbles: true }));
            }
        }, fromDateStr, toDateStr);

        await new Promise(r => setTimeout(r, 1000));
        await takeSnap('04_form_filled_updated.png');

        // ---------------------------------------------------------
        // 4. Generate Report (Click Show Report Submit Button)
        // ---------------------------------------------------------
        console.log('⏳ Generating Report...');

        // ดักจับกรณีเว็บขึ้น Alert แจ้งเตือน
        page.on('dialog', async dialog => {
            console.log('⚠️ Web Alert Message:', dialog.message());
            await dialog.accept();
        });

        // เตรียมจับ Tab ใหม่ (พร้อม Timeout 30 วินาที)
        const newPagePromise = new Promise((resolve, reject) => {
            const timer = setTimeout(() => reject(new Error('Report tab did not open within 30s!')), 30000);
            browser.on('targetcreated', async target => {
                if (target.type() === 'page') {
                    clearTimeout(timer);
                    resolve(await target.page());
                }
            });
        });

        // คลิกปุ่ม Submit ตรงกลางปุ่ม (ไม่ใส่ offset)
        const showReportBtn = '#ctl00_ContentPlaceHolder1_lnkShowReport';
        await page.waitForSelector(showReportBtn, { visible: true });
        await page.click(showReportBtn);
        console.log('   Click command sent. Waiting for ReportView tab...');

        const reportPage = await newPagePromise;
        if (!reportPage) throw new Error("Report tab did not open!");

        console.log('✅ Switched to New Report Tab');
        await reportPage.bringToFront();
        await reportPage.setViewport({ width: 928, height: 791 }); 

        // รอโหลด Crystal Report
        console.log('   Waiting 20s for Crystal Report Iframe...');
        await new Promise(r => setTimeout(r, 20000));
        await takeSnap('05_report_loaded.png'); 

        const reportClient = await reportPage.target().createCDPSession();
        await reportClient.send('Page.setDownloadBehavior', {
            behavior: 'allow',
            downloadPath: downloadPath
        });

        // ---------------------------------------------------------
        // 5. Crystal Report Export
        // ---------------------------------------------------------
        console.log('💾 Handling Crystal Report Export...');

        // 1. คลิกไอคอน Export
        console.log('   1. Clicking Export Icon...');
        const exportIconSelector = '[id$="_toptoolbar_export"]';
        try {
            await reportPage.waitForSelector(exportIconSelector, { timeout: 10000 });
            await reportPage.click(exportIconSelector, { offset: { x: 5, y: 7 } });
        } catch (e) {
            console.log('      ⚠️ Standard selector failed, trying aria-label...');
            await reportPage.click('#IconImg_รายงานรายละเอียดขออนุมัติใบโอทีของพนักงาน_toptoolbar_export');
        }
        await new Promise(r => setTimeout(r, 2000));

        // 2. Keyboard Navigation (Tab -> Enter -> Tab x3 -> Enter)
        console.log('   2. Navigating Export Options (Tab/Enter Sequence)...');
        await reportPage.keyboard.press('Tab'); await new Promise(r => setTimeout(r, 500));
        await reportPage.keyboard.press('Enter'); await new Promise(r => setTimeout(r, 2000));

        for(let i=0; i<3; i++) {
            await reportPage.keyboard.press('Tab');
            await new Promise(r => setTimeout(r, 500));
        }

        await reportPage.keyboard.press('Enter');
        await new Promise(r => setTimeout(r, 2000));

        // 3. คลิกปุ่ม Export Final Submit
        console.log('   3. Clicking Final Export Button...');
        const submitBtnSelector = '[id$="_dialog_submitBtn"]'; 
        try {
            await reportPage.waitForSelector(submitBtnSelector, { timeout: 10000 });
            await reportPage.click(submitBtnSelector, { offset: { x: 12, y: 1 } });
        } catch (e) {
            console.log('      ⚠️ Submit button selector failed, trying fallback...');
            await reportPage.keyboard.press('Enter');
        }
        
        console.log('      Export sequence completed. Waiting for download...');

        // ---------------------------------------------------------
        // 6. Wait for Download
        // ---------------------------------------------------------
        console.log('⬇️ Waiting for file...');
        let downloadedFile;
        for (let i = 0; i < 300; i++) { 
            await new Promise(r => setTimeout(r, 1000));
            if (fs.existsSync(downloadPath)) {
                const files = fs.readdirSync(downloadPath);
                downloadedFile = files.find(file => !file.endsWith('.crdownload') && (file.endsWith('.xls') || file.endsWith('.xlsx')));
                if (downloadedFile) break;
            }
        }

        if (!downloadedFile) throw new Error('Download failed or timed out');
        const originalFilePath = path.join(downloadPath, downloadedFile);
        console.log(`✅ Excel downloaded: ${originalFilePath}`);
        
        await browser.close(); 

        // ---------------------------------------------------------
        // 7. Convert & Email
        // ---------------------------------------------------------
        console.log('🔄 Converting to CSV UTF-8...');
        const workbook = xlsx.readFile(originalFilePath);
        const worksheet = workbook.Sheets[workbook.SheetNames[0]];
        const csvContent = xlsx.utils.sheet_to_csv(worksheet);
        
        const csvFileName = downloadedFile.replace(/\.[^/.]+$/, "") + ".csv";
        const csvFilePath = path.join(downloadPath, csvFileName);

        fs.writeFileSync(csvFilePath, '\uFEFF' + csvContent, { encoding: 'utf8' });
        console.log(`✅ Converted to: ${csvFilePath}`);
        fs.unlinkSync(originalFilePath); 

        console.log('📧 Sending email to: ' + EMAIL_CONFIG.to);
        const transporter = nodemailer.createTransport({
            service: 'gmail',
            auth: {
                user: EMAIL_CONFIG.user,
                pass: EMAIL_CONFIG.pass
            }
        });

        await transporter.sendMail({
            from: `"Overtime Reporter" <${EMAIL_CONFIG.user}>`,
            to: EMAIL_CONFIG.to,
            subject: EMAIL_CONFIG.subject,
            text: `ถึง ผู้เกี่ยวข้อง\nรายงานการทำงานล่วงเวลาประจำวัน\nด้วยความนับถือ\nBOT REPORT`,
            attachments: [{ filename: csvFileName, path: csvFilePath }]
        });
        console.log('✅ Email sent successfully!');

    } catch (error) {
        console.error('❌ Error occurred:', error);
        try {
            if (page && !page.isClosed()) await page.screenshot({ path: '99_error_final.png', fullPage: true });
        } catch(e){}
        if (browser) await browser.close();
        process.exit(1);
    }
})();
