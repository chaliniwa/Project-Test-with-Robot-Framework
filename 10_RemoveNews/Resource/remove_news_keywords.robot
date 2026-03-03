*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    remove_news_variables.robot

*** Keywords ***
Login And Navigate To News
    [Arguments]    ${email}    ${pass_val}
    Input Text        ${locEmail}    ${email}
    Input Password    ${locPass}     ${pass_val}
    Click Button      ${locLoginBtn}
    Click Link        ${a_news}

Check Deletion Alert
    [Arguments]    ${row_idx}    ${NewsId}
    # เข้าสู่หน้าข่าวและเตรียมลบ
    Click Link           //a[@href="ViewNews?newsID=${NewsId}"]
    Execute JavaScript   window.scrollTo(0, document.body.scrollHeight)
    Wait Until Element Is Visible    ${a_newsDelete}    10s
    Click Element        ${a_newsDelete}
    
    # ตรวจสอบแจ้งเตือน
    ${status}    ${alert_msg}=    Run Keyword And Ignore Error    
    ...    Handle Alert    action=DISMISS    timeout=5s
    
    IF    '${status}' == 'PASS'
        Write Excel Cell    ${row_idx}    7    Pass
        Write Excel Cell    ${row_idx}    8    Alert: ${alert_msg}
    ELSE
        Write Excel Cell    ${row_idx}    7    Fail
        Write Excel Cell    ${row_idx}    8    ไม่พบ Alert (ข้อมูลอาจถูกลบไปแล้ว)
    END