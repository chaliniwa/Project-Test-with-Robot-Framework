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