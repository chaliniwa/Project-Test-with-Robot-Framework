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

Find And Handle Officer Deletion
    [Arguments]    ${idx}    ${idOfficer}    ${expected_action}
    ${rowCount}    Get Element Count    ${table}//tbody/tr
    
    FOR    ${row_idx}    IN RANGE    1    ${rowCount}+1
        ${status}    Run Keyword And Return Status    
        ...    Table Row Should Contain    ${table}    ${row_idx}    ${idOfficer}
        
        IF    ${status}
            ${btn_delete}    Set Variable    ${table}//tbody/tr[${row_idx}]//a[contains(text(),'ลบ')]
            # คลิกปุ่มลบด้วย JavaScript เพื่อเลี่ยงการโดนบดบัง
            Execute JavaScript    document.evaluate(`${btn_delete}`, document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue.click()

            IF    '${expected_action}' == 'ACCEPT'
                Handle Alert    action=ACCEPT
                Wait Until Page Does Not Contain    ${idOfficer}    timeout=5s
                Write Excel Cell    ${idx}    8    pass
                Write Excel Cell    ${idx}    9    ลบสำเร็จ: ไม่พบ ID ${idOfficer}
            
            ELSE IF    '${expected_action}' == 'DISMISS'
                Handle Alert    action=DISMISS
                Page Should Contain    ${idOfficer}
                Write Excel Cell    ${idx}    8    pass
                Write Excel Cell    ${idx}    9    ยกเลิกสำเร็จ: ID ${idOfficer} ยังอยู่
            END
            BREAK
        END
    END