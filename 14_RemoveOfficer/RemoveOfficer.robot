*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary

*** Variables ***
${URL}             http://localhost:8082/ProjectWeb/loginadmin
${BROWER}          Chrome
${locEmail}        //input[@id='email']
${locPass}         //input[@id='password']
${locLoginBtn}     //button[contains(text(),'เข้าสู่ระบบ')]
${a_Officer}       //a[contains(text(),'รายชื่อเจ้าหน้าที่')]
${table}           //table[@class="officer-table"]
${ExcelData}       14_Data_RemoveOfficer.xlsx
${rows}            2
*** Test Cases ***
Choice Remove Officer
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${idx}    IN RANGE    2    ${rows}+1 
        ${allow}    Read Excel Cell    ${idx}    1
        IF    '${allow}' == 'y' 
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.5s

            ${email}    Read Excel Cell    ${idx}    3
            ${pass_val}    Read Excel Cell    ${idx}    4
            Input Text        ${locEmail}    ${email}
            Input Password    ${locPass}     ${pass_val}
            Click Button      ${locLoginBtn}
            Click Link        ${a_Officer}
            
            Press Keys    None    CONTROL+-
            Press Keys    None    CONTROL+-
            
            ${idOfficer}    Read Excel Cell    ${idx}    5

            ${rowCount}    Get Element Count    ${table}//tbody/tr
            
            FOR    ${row_idx}    IN RANGE    1    ${rowCount}+1
                ${status_row}    Run Keyword And Return Status    
                ...    Table Row Should Contain    ${table}    ${row_idx}    ${idOfficer}
                
                IF    ${status_row}
                    ${btn_delete}    Set Variable    ${table}//tbody/tr[${row_idx}]//a[contains(text(),'ลบ')]
                    Execute JavaScript    document.evaluate(`${btn_delete}`, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue.click()
                    
                    ${status_alert}    ${alert_msg}=    Run Keyword And Ignore Error    Handle Alert    action=DISMISS    timeout=5s
                    
                    IF    '${status_alert}' == 'PASS'
                        Write Excel Cell    ${idx}    7    Pass
                        Write Excel Cell    ${idx}    8    พบแจ้งเตือน: ${alert_msg}
                    ELSE
                        Write Excel Cell    ${idx}    7    Fail
                        Write Excel Cell    ${idx}    8    Fail: ไม่พบแจ้งเตือนยืนยันการลบ
                    END
                    BREAK
                END
            END
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents