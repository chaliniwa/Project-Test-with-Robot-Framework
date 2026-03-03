*** Settings ***
Library     SeleniumLibrary             
Library     String
Library     ExcelLibrary

*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginofficer
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_News}             //a[text()='ข่าว/ประกาศ']
${a_NewsId}           //a[@href="ViewNews?newsID=21"]
${a_EditNews}         //a[contains(text(),'แก้ไข')]
${InputNewsName}      //input[@id='newsName']
${InputDetail}        //textarea[@id='newsDetail']
${InputFile}          //input[@type="file"]
${BtnSave}            //button[contains(text(),'บันทึกการเปลี่ยนแปลง')]
${footer}             //footer[1]
${ExcelData}          09_Data_EditNews.xlsx
${row_end}            21

*** Test Cases ***
TC Edit News Complete Workflow
    Open Excel Document    ${ExcelData}    Sheet1
    
    FOR    ${i}    IN RANGE    2    ${row_end}+1
        ${allow}    Read Excel Cell    ${i}    1
        IF    '${allow}' == 'y'
            Open Browser    ${URL}    ${Chrome}    options=add_argument("--no-sandbox"); add_argument("--disable-dev-shm-usage"); add_experimental_option('detach', True)
            Maximize Browser Window
            Set Selenium Speed    0.2

            ${OfficerEmail}    Read Excel Cell    ${i}    3
            ${OfficerPass}     Read Excel Cell    ${i}    4
            Input Text        ${LogInputEmail}       ${OfficerEmail}
            Input Password    ${LogInputPassword}    ${OfficerPass}
            Click Button      ${BtnLogin}
            
            ${is_immediate_500}    Run Keyword And Return Status    Page Should Contain    HTTP Status 500
            
            IF    ${is_immediate_500}
                Write Excel Cell    ${i}    9     Fail
                Write Excel Cell    ${i}    10    Server Error 500: Database Connection Failed
            ELSE
                Wait Until Element Is Visible    ${a_News}    10s
                Click Link        ${a_News}   
                Click Link        ${a_NewsId}
                Scroll Element Into View    ${footer} 
                Click Link        ${a_EditNews}
                Wait Until Element Is Visible    ${InputNewsName}    10s

                ${NewsName}       Read Excel Cell    ${i}    5
                IF    "${NewsName}" == "None"
                    Input Text    ${InputNewsName}    ${EMPTY}
                ELSE
                    Input Text    ${InputNewsName}    ${NewsName}
                END
                
                ${NewsDetail}     Read Excel Cell    ${i}    6
                IF    "${NewsDetail}" == "None"
                    Input Text    ${InputDetail}      ${EMPTY}
                ELSE
                    Input Text    ${InputDetail}      ${NewsDetail}
                END

                ${ImageName}      Read Excel Cell    ${i}    7
                IF    "${ImageName}" != "None"
                    Choose File    ${InputFile}    C:/Users/icefe/Downloads/${ImageName}
                END
                
                Click Button    ${BtnSave}

                ${expResult}      Read Excel Cell    ${i}    8
                ${ResultStatus}   Run Keyword And Return Status    Title Should Be    ${expResult} 
                ${Titel}          Get Title

                IF    ${ResultStatus}
                    Write Excel Cell    ${i}    9     Pass
                    Write Excel Cell    ${i}    10    Title Page : ${Titel}
                ELSE
                    ${input_visible}    Run Keyword And Return Status    Element Should Be Visible    ${InputNewsName}
                    
                    IF    ${input_visible}
                        ${valMsgName}    Get Element Attribute    ${InputNewsName}    validationMessage
                        ${valMsgDet}     Get Element Attribute    ${InputDetail}      validationMessage
                        ${valMsgFile}    Get Element Attribute    ${InputFile}        validationMessage

                        IF    $valMsgName != ''
                            Write Excel Cell    ${i}    10   NewsName : ${valMsgName}
                        ELSE IF    $valMsgDet != ''
                            Write Excel Cell    ${i}    10   NewsDetail : ${valMsgDet}
                        ELSE IF    $valMsgFile != ''
                            Write Excel Cell    ${i}    10   NewsFile : ${valMsgFile}
                        ELSE
                            Write Excel Cell    ${i}    10   Validation Fail: ${Titel}
                        END
                    ELSE
                        Write Excel Cell    ${i}    10   Server Error Occurred : ${Titel}
                    END
                    Write Excel Cell    ${i}    9     Fail
                END
            END
            
            Save Excel Document    ${ExcelData}
            Close Browser
        END
    END
    Close All Excel Documents