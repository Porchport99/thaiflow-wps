# ThaiFlow • กระจายอักษรไทยใน WPS Writer

จัดเนื้อหาไทยให้ชิดทั้งสองขอบด้วย Thai Justify ของ WPS โดยไม่เติมช่องว่างหรืออักขระแฝง บรรทัดสุดท้ายจบตามธรรมชาติ เหมาะกับรายงานและหนังสือที่มีข้อความหลายบรรทัด

**Windows · WPS Writer Desktop · ทำงานออฟไลน์ · MIT**

## เริ่มใช้

1. [ดาวน์โหลด ZIP](https://github.com/Porchport99/thaiflow-wps/archive/refs/heads/main.zip) แล้วแตกไฟล์ทั้งหมด
2. บันทึกงานและปิด WPS ทุกหน้าต่าง จากนั้นดับเบิลคลิก **Install.cmd** แล้วเปิด Writer ใหม่
3. คลิกในย่อหน้าหรือลากเลือกหลายย่อหน้า เปิดแท็บ **ThaiFlow** แล้วกด **กระจายอักษรไทย**

ถ้าไม่เห็นแท็บ หรือ WPS รุ่นที่ใช้ไม่รองรับ JS Add-in ให้เลือกข้อความใน Writer แล้วดับเบิลคลิก **Quick.cmd** ใช้ Windows PowerShell 5.1 และ COM กับหน้าต่าง Writer ที่เชื่อมต่อได้ ควรเปิด Writer เพียง instance เดียว ตรวจเอกสารที่ใช้งานอยู่ก่อนเรียก หากนโยบายเครื่องห้ามรันสคริปต์ โปรดติดต่อผู้ดูแลระบบ

## คำสั่งบนริบบอน

| ปุ่ม | ผลลัพธ์ |
| --- | --- |
| กระจายอักษรไทย | จัดทั้งย่อหน้าที่เลือกและมีอักษร ก–ฮ รวมถึงย่อหน้าที่มีไทยปนภาษาอื่น |
| ตรวจย่อหน้า | นับย่อหน้าที่ต้องจัด ย่อหน้าที่จัดแล้ว และย่อหน้าที่มีช่องว่างติดกันตั้งแต่สองช่อง โดยไม่เปลี่ยนเอกสาร |
| ชิดซ้าย | ตั้งย่อหน้าไทยที่เลือกให้ชิดซ้าย หากต้องการคืนค่าเดิมให้ใช้ Ctrl+Z |
| ตรวจและจัดทั้งเอกสาร | แสดงจำนวนก่อนยืนยัน ข้ามหัวเรื่องตาม Outline Level ตาราง รายการ และย่อหน้าที่ไม่ได้ชิดซ้ายหรือจัดเต็มแนวแบบปกติหรือแบบไทย |

คำสั่งที่เลือกเองมีผลกับหัวเรื่องและตารางด้วย การย้อนกลับอาจต้องกด Ctrl+Z หลายครั้งในรุ่นที่ไม่มี UndoRecord คำสั่งทั้งหมดไม่บันทึกไฟล์ให้เอง

## ลองกับข้อความนี้

> น้ำขึ้นให้รีบตัก เมื่อเราเขียนข้อความภาษาไทยหลายบรรทัดในเอกสารที่มีความกว้างจำกัด การเฉลี่ยระยะระหว่างตัวอักษรช่วยลดช่องว่างขนาดใหญ่และทำให้อ่านเนื้อหาได้ต่อเนื่องยิ่งขึ้น

ลองปรับความกว้างจนข้อความขึ้นสามบรรทัดแล้วเปรียบเทียบกับการจัดเต็มแนวทั่วไป ย่อหน้าสั้นบรรทัดเดียวอาจดูเหมือนเดิม ผลการตัดคำและระยะจริงขึ้นกับฟอนต์และ WPS การตรวจย่อหน้าอ่านค่าจัดแนว ไม่ได้วัดพิกเซลบนหน้าจอ

## การติดตั้งและถอนออก

ตัวติดตั้งคัดลอกไฟล์รันไทม์ 3 ไฟล์ไปยัง %APPDATA%\Kingsoft\wps\jsaddons\thaiflow-wps_1.0.0 และสำรอง publish.xml ก่อนแก้เฉพาะรายการ thaiflow-wps ใช้ **Uninstall.cmd** ขณะปิด WPS เพื่อถอนการลงทะเบียน ไฟล์และสำเนาสำรองยังอยู่ในเครื่อง ไม่มีเซิร์ฟเวอร์และไม่มีการส่งข้อความออกจากเครื่อง

## Development

Edit flow.js and ribbon.xml, then rerun Install.cmd and restart Writer. No npm dependencies. Run **node test.js** with Node.js 18+ for the mock host suite. Run **powershell.exe -NoProfile -File setup.ps1 -Test** to test registration in a new temporary directory.

The add-in uses [Thai Justify (9)](https://learn.microsoft.com/en-us/office/vba/api/word.wdparagraphalignment) and verifies alignment after writing. Quick.ps1 is a separate Windows COM fallback. Tested the formatting API and fallback with WPS Writer 12.1.0.29681 on Windows. Ribbon availability depends on the host build. To smoke-test a release, restart Writer, try the sample above, cancel the document preview, then verify Ctrl+Z and reopen a saved DOCX.
