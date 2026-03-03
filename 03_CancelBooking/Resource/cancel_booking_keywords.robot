*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   cancel_booking_variables.robot

*** Keywords ***
Login To System
    [Arguments]    ${id_card}    ${password}
    Input Text        ${locIdCard}    ${id_card}
    Input Password    ${locPass}      ${password}
    Click Button      ${BtnlocLogin}

Check Status And Write Result
    [Arguments]    ${row_index}    ${expected_result}
    # 1. ตรวจสอบ Error 500
    ${is_error_500}    Run Keyword And Return Status    Page Should Contain    HTTP Status 500
    
    IF    ${is_error_500}
        Write Excel Cell    ${row_index}    6    Fail
        Write Excel Cell    ${row_index}    7    เกิด error 500
    ELSE
        # 2. ดึงข้อความสถานะและล้างคำที่ไม่ต้องการออก
        ${fullText}      Get Text    ${locStatus}
        ${statusOnly}    Replace String    ${fullText}    สถานะการจอง:    ${EMPTY}
        ${statusOnly}    Strip String      ${statusOnly}
        
        # 3. เปรียบเทียบผลลัพธ์
        ${is_match}    Run Keyword And Return Status    Should Be Equal As Strings    ${statusOnly}    ${expected_result}
        
        IF    ${is_match}
            Write Excel Cell    ${row_index}    6    Pass
        ELSE
            Write Excel Cell    ${row_index}    6    Fail
        END
        Write Excel Cell    ${row_index}    7    สถานะถูกเปลี่ยนเป็น : ${statusOnly}
    END