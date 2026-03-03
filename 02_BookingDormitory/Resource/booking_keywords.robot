*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   booking_variables.robot

*** Keywords ***
Login To Dormitory System
    [Arguments]    ${id_card}    ${password}
    Input Text        ${locIdCard}    ${id_card}
    Input Password    ${locPass}      ${password}
    Click Button      ${BtnlocLogin}

Process Booking And Verify Conditions
    [Arguments]    ${row_idx}
    ${full_status_text}    Get Text    ${locStatus}
    ${full_limit_text}     Get Text    ${locTotalBook}
    ${btn_visible}         Run Keyword And Return Status    Element Should Be Visible    ${BtnBook}

    # กรณีที่ 1: สถานะดำเนินการเสร็จสิ้น
    IF    "ดำเนินการเสร็จสิ้น" in "${full_status_text}"
        Write Excel Cell    ${row_idx}    8    ${full_status_text}
        IF    ${btn_visible} == ${FALSE}
            Write Excel Cell    ${row_idx}    7    Pass
        ELSE
            Write Excel Cell    ${row_idx}    7    Fail (พบปุ่มจองทั้งที่เสร็จสิ้นแล้ว)
            Write Excel Cell    ${row_idx}    8    พบปุ่มจองทั้งที่เสร็จสิ้นแล้ว
        END

    # กรณีที่ 2: สามารถจองได้อีก 0 ครั้ง
    ELSE IF    "0 ครั้ง" in "${full_limit_text}"
        Write Excel Cell    ${row_idx}    8    ${full_limit_text}
        IF    ${btn_visible} == ${FALSE}
            Write Excel Cell    ${row_idx}    7    Pass
        ELSE
            Write Excel Cell    ${row_idx}    7    Fail (พบปุ่มจองทั้งที่โควตาหมด)
        END

    # กรณีที่ 3: ยังไม่เสร็จสิ้นและยังมีสิทธิ์จอง (กดจองใหม่)
    ELSE
        IF    ${btn_visible}
            Click Button    ${BtnBook}
            Handle Alert    action=ACCEPT
            # รอข้อความสีเขียวปรากฏ
            Wait Until Element Is Visible    ${locSuccessMsg}    10s
            ${success_text}    Get Text      ${locSuccessMsg}
            Write Excel Cell    ${row_idx}    8    ${success_text}
            Write Excel Cell    ${row_idx}    7    Pass
        ELSE
            Write Excel Cell    ${row_idx}    7    Fail (ไม่พบปุ่มจองในสถานะที่ควรจองได้)
        END
    END