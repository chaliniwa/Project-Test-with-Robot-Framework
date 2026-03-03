*** Variables ***
${URL}                http://localhost:8082/ProjectWeb/loginofficer
${Chrome}             Chrome
${LogInputEmail}      //input[@id='email']
${LogInputPassword}   //input[@id='password'] 
${BtnLogin}           //button[contains(text(),'เข้าสู่ระบบ')]
${a_AddNews}          //a[contains(text(),'เพิ่มข้อมูลข่าว/ประกาศ')]
${InputNewsName}      //input[@id='newsName']
${InputDetail}        //textarea[@id='newsDetail']
${InputFile}          //input[@type="file"]
${BtnAddNews}         //button[contains(text(),'เพิ่มข่าวสาร')]
${footer}             //footer[p='© 2024 มหาวิทยาลัยแม่โจ้']
${ExcelData}          08_Data_AddNews.xlsx
${row_end}            21