*** Settings ***
Library    SeleniumLibrary
Library    String
Library    ExcelLibrary
Resource   search_variables.robot

*** Keywords ***
Login To Admin System
    [Arguments]    ${Email}    ${Password}
    Input Text        ${LogInputEmail}       ${Email}
    Input Password    ${LogInputPassword}    ${Password}
    Click Button      ${BtnLogin}
    Click Element     ${a_viewStu}

Validate Search Field Empty
    [Arguments]    ${row_idx}
    # บังคับให้เบราว์เซอร์ตรวจสอบสถานะความว่างเปล่าผ่าน JavaScript
    Execute JavaScript    document.querySelector('input[type="search"]').reportValidity()
    ${valMsg}    Get Element Attribute    ${InputSearch}    validationMessage
    
    IF    '${valMsg}' != ''
        Write Excel Cell    ${row_idx}    7    Pass
        Write Excel Cell    ${row_idx}    8    Validation : ${valMsg}
    ELSE
        Write Excel Cell    ${row_idx}    7    Fail
        Write Excel Cell    ${row_idx}    8    Fail : No Validation Message
    END

Search And Verify Table Data
    [Arguments]    ${row_idx}    ${SearchText}
    Input Text    ${InputSearch}    ${SearchText}
    
    # นับจำนวนแถวที่มีในตารางปัจจุบัน
    ${stu_count}    Get Element Count    ${TableStu}//tbody/tr

    FOR    ${stu_row}    IN RANGE    1    ${stu_count}+1 
        ${found}    Run Keyword And Return Status 
        ...    Table Row Should Contain    ${TableStu}    ${stu_row}    ${SearchText}
        
        IF    ${found}
            Write Excel Cell    ${row_idx}    7    Pass
            Write Excel Cell    ${row_idx}    8    พบข้อมูล ${SearchText}
        ELSE
            Write Excel Cell    ${row_idx}    7    Fail
            ${getTxt}    Get Text    ${TableStu}//tbody/tr[${stu_row}]
            Write Excel Cell    ${row_idx}    8    ${getTxt}
        END
    END