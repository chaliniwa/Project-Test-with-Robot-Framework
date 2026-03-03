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
${rows}           2
${ExcelData}      10_Choice_RemoveNews.xlsx

*** Test Cases ***
Assign Student To Room
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${rows}+1 
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y' 
            OPEN BROWSER    ${URL}    ${BROWER}
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.3s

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
            
            Click Element     ${a_newsDelete}
            
            ${status}    ${alert_msg}=    Run Keyword And Ignore Error    Handle Alert    action=DISMISS    timeout=5s
            
            IF    '${status}' == 'PASS'
                Write Excel Cell    ${i}    7    Pass
                Write Excel Cell    ${i}    8    Alert: ${alert_msg}
            ELSE
                Write Excel Cell    ${i}    7    Fail
                Write Excel Cell    ${i}    8    ไม่พบ Alert (ข้อมูลอาจถูกลบไปแล้ว)
            END

            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents