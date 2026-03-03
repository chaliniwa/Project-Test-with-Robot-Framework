*** Settings ***
Library  SeleniumLibrary             
Library    String
Library    ExcelLibrary
*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginadmin
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_viewStu}          //a[contains(text(),'รายชื่อนักศึกษา')]
${InputSearch}        //input[@type="search"]
${TableStu}           //table[@id='studentTable']
${ExcelData}          06_Data_ViewBookingByCriteria.xlsx
${row}                5

*** Test Cases ***
TC Add Officer 
    Open Excel Document    ${ExcelData}    Sheet1
    FOR    ${i}    IN RANGE    2    ${row}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'

            Open Browser  ${URL}    ${Chrome} 
            ...    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach',True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            ${AddminEmail}    Read Excel Cell    ${i}       3
            Input Text        ${LogInputEmail}    ${AddminEmail}
            ${AddminPass}     Read Excel Cell    ${i}       4
            Input Password    ${LogInputPassword}    ${AddminPass}
            Click Button      ${BtnLogin} 
            Click Element     ${a_viewStu}
            
            ${Text}    Read Excel Cell    ${i}    5
            
            # --- ส่วนตรวจสอบช่องค้นหา ---
            IF    "${Text}" == "None"
                # บังคับให้เบราว์เซอร์ตรวจสอบสถานะความว่างเปล่า
                Execute JavaScript    document.querySelector('input[type="search"]').reportValidity()
                ${valMsgSearch}    Get Element Attribute    ${InputSearch}    validationMessage
                
                IF    '${valMsgSearch}' != ''
                    Write Excel Cell    ${i}    7     Pass
                    Write Excel Cell    ${i}    8     Validation : ${valMsgSearch}
                ELSE
                    Write Excel Cell    ${i}    7     Fail
                    Write Excel Cell    ${i}    8     Fail : No Validation Message
                END
            ELSE
                # กรณีมีข้อมูลให้พิมพ์ค้นหาปกติ
                Input Text    ${InputSearch}    ${Text}
                
                # --- ตรวจสอบข้อมูลในตาราง ---
                ${stu_count}     Get Element Count    ${TableStu}//tbody/tr

                FOR    ${stu_row}    IN RANGE    1    ${stu_count}+1 
                    ${found_room}    Run Keyword And Return Status 
                    ...    Table Row Should Contain    ${TableStu}    ${stu_row}    ${Text}
                    IF    ${found_room}
                        Write Excel Cell    ${i}    7    Pass
                        Write Excel Cell    ${i}    8    พบข้อมูล ${Text}
                    ELSE
                        Write Excel Cell    ${i}    7    Fail
                        ${getTxt}    Get Text    ${TableStu}//tbody/tr
                        Write Excel Cell    ${i}    8    ${getTxt}
                    END
                END
            END

            Close Browser
        END
    END
    Save Excel Document    ${ExcelData}
    Close All Excel Documents