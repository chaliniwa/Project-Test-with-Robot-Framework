*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}            http://localhost:8082/ProjectWeb/HomeOfficer
${BROWER}         Chrome
${locEmail}       //input[@id='email']
${locPass}        //input[@id='password']
${locLoginBtn}    //button[contains(text(),'เข้าสู่ระบบ')]
${a_news}         //a[@href="ListNews"]
${a_newsDelete}   //a[contains(text(),'ลบ')]
${rows}           3
${ExcelData}      10_Data_RemoveNews.xlsx

*** Test Cases ***
Choice Remove New
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${rows}+1 
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y' 
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.7s

            # Login และเข้าสู่หน้าข่าวสาร
            ${email}    Read Excel Cell    ${i}    3
            ${pass_val}    Read Excel Cell    ${i}    4
            Input Text        ${locEmail}    ${email}
            Input Password    ${locPass}     ${pass_val}
            Click Button      ${locLoginBtn}
            Click Link        ${a_news}
            
            ${NewsId}    Read Excel Cell    ${i}    5
            
            Click Link        //a[@href="ViewNews?newsID=${NewsId}"]
            Execute JavaScript    window.scrollTo(0, document.body.scrollHeight)
            Wait Until Element Is Visible    ${a_newsDelete}    10s
            
            # คลิกปุ่มลบ
            Click Element     ${a_newsDelete}
            
            # รอให้ Alert ปรากฏขึ้นมา
            # --- ส่วนตรวจสอบและจัดการ Alert ตามค่าจาก Excel ---
            #${has_alert}    Run Keyword And Return Status    
            #...    Wait For Expected Condition    alert_is_present    timeout=10s
            
            #IF    ${has_alert}
                ${ActionFromExcel}    Read Excel Cell    ${i}    6
                
                IF    '${ActionFromExcel}' == 'ACCEPT'
                    # กรณีต้องการยืนยันลบ
                    Handle Alert    action=ACCEPT
                    Sleep    2s
                    # 1. ตรวจสอบว่ากลับมาที่หน้า ListNews (เช็ค Title)
                    ${has_title}    Run Keyword And Return Status    Title Should Be    ข้อมูลข่าวสารภายในหอพัก
                    
                    # 2. ตรวจสอบเพิ่มเติมว่า ID ข่าวนั้นต้องหายไปจากหน้าเว็บ
                    ${is_deleted}    Run Keyword And Return Status    Page Should Not Contain    ID: ${NewsId}
                    
                    IF    ${has_title} and ${is_deleted}
                        Write Excel Cell    ${i}    8    Pass
                        Write Excel Cell    ${i}    9    กดยืนยันสำเร็จ: ข่าวไอดี ${NewsId} ถูกลบและหายไปจากระบบแล้ว
                    ELSE
                        Write Excel Cell    ${i}    8    Fail
                        Write Excel Cell    ${i}    9    พบปัญหา: ระบบไม่เปลี่ยนหน้า หรือข้อมูลข่าว ${NewsId} ยังค้างอยู่
                    END

                ELSE IF    '${ActionFromExcel}' == 'DISMISS'
                    # กรณีต้องการยกเลิกการลบ
                    Handle Alert    action=DISMISS
                    Sleep    2s
                    # ตรวจสอบว่ายังอยู่ที่หน้าเดิม (เช็คว่าปุ่มลบยังอยู่)
                    ${has_btnDelete}    Run Keyword And Return Status    Page Should Contain Element    ${a_newsDelete}
                    
                    IF    ${has_btnDelete}
                        Write Excel Cell    ${i}    8    Pass
                        Write Excel Cell    ${i}    9    กดยกเลิกสำเร็จ: ข่าวไอดี ${NewsId} ยังแสดงผลที่หน้าเดิม
                    ELSE
                        Write Excel Cell    ${i}    8    Fail
                        Write Excel Cell    ${i}    9    กดยกเลิกสำเร็จแต่หน้าเว็บเปลี่ยนไป (ไม่พบปุ่มลบ)
                    END
                END
            #ELSE
            #    Write Excel Cell    ${i}    8    Fail
            #    Write Excel Cell    ${i}    9    ไม่พบ Alert แจ้งเตือนยืนยันการลบ
            #END

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents