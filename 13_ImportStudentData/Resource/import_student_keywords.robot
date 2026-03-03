*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   import_student_variables.robot

*** Keywords ***
Login To Admin System
    [Arguments]    ${email}    ${password}
    Input Text        ${LogInputEmail}       ${email}
    Input Password    ${LogInputPassword}    ${password}
    Click Button      ${BtnLogin}
    Wait Until Element Is Visible    ${BtnImportStu}    10s
    Click Element     ${BtnImportStu}

Upload Student File
    [Arguments]    ${file_name}
    ${FILE_NAME_STR}    Convert To String    ${file_name}
    IF    '${FILE_NAME_STR}' == 'None' or '${FILE_NAME_STR}' == ''
        Log    ไม่ระบุไฟล์
    ELSE
        Choose File    ${LOC_INPUT_FILE}    C:/Users/icefe/Downloads/${FILE_NAME_STR}
    END
    Wait Until Element Is Visible    ${BtnUp}    10s
    Click Button    ${BtnUp}

Verify Upload Result And Write Excel
    [Arguments]    ${row_idx}
    # จัดการ Alert ทันทีเพื่อป้องกัน Error
    ${msg}    Handle Alert    action=ACCEPT
    Sleep    3s 
    
    # ตรวจสอบสถานะต่างๆ หลังการอัปโหลด
    ${is_server_error}    Run Keyword And Return Status    Wait Until Page Contains Element    ${ERR_500_LOCATOR}    timeout=5s
    ${is_conn_reset}      Run Keyword And Return Status    Title Should Be    localhost
    
    IF    ${is_server_error}
        Write Excel Cell    ${row_idx}    7    Fail
        Write Excel Cell    ${row_idx}    8    Server Error 500: ${msg}
    ELSE IF    ${is_conn_reset}
        Write Excel Cell    ${row_idx}    7    Fail
        Write Excel Cell    ${row_idx}    8    Connection Reset
    ELSE
        ${success}    Run Keyword And Return Status    Page Should Contain    บันทึกข้อมูลสำเร็จ
        IF    ${success}
            Write Excel Cell    ${row_idx}    7    Pass
            Write Excel Cell    ${row_idx}    8    อัปโหลดสำเร็จ: ${msg}
        ELSE
            Write Excel Cell    ${row_idx}    7    Fail
            Write Excel Cell    ${row_idx}    8    ระบบแจ้งเตือน: ${msg}
        END
    END