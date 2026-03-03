*** Settings ***
Library     SeleniumLibrary
Library     ExcelLibrary
Resource    remove_news_variables.robot

*** Keywords ***
Login And Navigate To News List
    [Arguments]    ${email}    ${pass_val}
    Input Text        ${locEmail}    ${email}
    Input Password    ${locPass}     ${pass_val}
    Click Button      ${locLoginBtn}
    Click Link        ${a_news}

Handle News Deletion Alert
    [Arguments]    ${row_idx}    ${NewsId}    ${ActionFromExcel}
    # เข้าหน้าข่าวและเลื่อนไปลบ
    Click Link           //a[@href="ViewNews?newsID=${NewsId}"]
    Execute JavaScript   window.scrollTo(0, document.body.scrollHeight)
    Wait Until Element Is Visible    ${a_newsDelete}    10s
    Click Element        ${a_newsDelete}

    IF    '${ActionFromExcel}' == 'ACCEPT'
        Handle Alert    action=ACCEPT
        Sleep    2s
        ${has_title}    Run Keyword And Return Status    Title Should Be    ${ListNewsTitle}
        ${is_deleted}   Run Keyword And Return Status    Page Should Not Contain    ID: ${NewsId}
        
        IF    ${has_title} and ${is_deleted}
            Write Excel Cell    ${row_idx}    8    Pass
            Write Excel Cell    ${row_idx}    9    กดยืนยันสำเร็จ: ข่าวไอดี ${NewsId} ถูกลบแล้ว
        ELSE
            Write Excel Cell    ${row_idx}    8    Fail
            Write Excel Cell    ${row_idx}    9    พบปัญหา: ระบบไม่เปลี่ยนหน้า หรือข่าว ${NewsId} ยังค้างอยู่
        END

    ELSE IF    '${ActionFromExcel}' == 'DISMISS'
        Handle Alert    action=DISMISS
        Sleep    2s
        ${has_btnDelete}    Run Keyword And Return Status    Page Should Contain Element    ${a_newsDelete}
        
        IF    ${has_btnDelete}
            Write Excel Cell    ${row_idx}    8    Pass
            Write Excel Cell    ${row_idx}    9    กดยกเลิกสำเร็จ: ข่าวไอดี ${NewsId} ยังอยู่
        ELSE
            Write Excel Cell    ${row_idx}    8    Fail
            Write Excel Cell    ${row_idx}    9    กดยกเลิกสำเร็จแต่หน้าเว็บเปลี่ยนไป
        END
    END