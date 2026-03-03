*** Variables ***
${URL}             http://localhost:8082/ProjectWeb/HomeOfficer
${BROWER}          Chrome
${locEmail}        //input[@id='email']
${locPass}         //input[@id='password']
${locLoginBtn}     //button[contains(text(),'เข้าสู่ระบบ')]
${a_news}          //a[@href="ListNews"]
${a_newsDelete}    //a[contains(text(),'ลบ')]
${ExcelData}       10_Data__Choice_RemoveNews.xlsx
${rows_count}      3
${ListNewsTitle}   ข้อมูลข่าวสารภายในหอพัก