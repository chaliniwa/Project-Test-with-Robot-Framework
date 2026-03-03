*** Settings ***
Library    SeleniumLibrary
Library    ExcelLibrary
Resource   remove_officer_variables.robot

*** Keywords ***
Login To Admin System
    [Arguments]    ${email}    ${pass_val}
    Input Text        ${locEmail}    ${email}
    Input Password    ${locPass}     ${pass_val}
    Click Button      ${locLoginBtn}
    Click Link        ${a_Officer}
    # ซูมออกเพื่อให้เห็นตารางครอบคลุม
    Press Keys        None    CONTROL+-
    Press Keys        None    CONTROL+-

Find Officer And Verify Delete Alert
    [Arguments]    ${idx}    ${idOfficer}
    ${rowCount}    Get Element Count    ${table}//tbody/tr
    
    FOR    ${row_idx}    IN RANGE    1    ${rowCount}+1
        ${status_row}    Run Keyword And Return Status    
        ...    Table Row Should Contain    ${table}    ${row_idx}    ${idOfficer}
        
        IF    ${status_row}
            ${btn_delete}    Set Variable    ${table}//tbody/tr[${row_idx}]//a[contains(text(),'ลบ')]
            # คลิกปุ่มลบด้วย JavaScript เพื่อเลี่ยงปัญหาปุ่มโดนบดบัง
            Execute JavaScript    document.evaluate(`${btn_delete}`, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue.click()
            
            # ตรวจสอบการปรากฏของ Alert
            ${status_alert}    ${alert_msg}=    Run Keyword And Ignore Error    
            ...    Handle Alert    action=DISMISS    timeout=5s
            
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