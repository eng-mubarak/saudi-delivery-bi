# دليل تجميع تقرير FASTREACH في Power BI

الملف ده بيقولك خطوة بخطوة إيه اللي تعمله في Power BI Desktop عشان تطلع التقرير اللي متحدد في `FASTREACH_PowerBI_Build_Spec.txt`. مش مطلوب منك تكتب أي كود بنفسك، كل حاجة جاهزة للنسخ واللصق.

**الوقت المتوقع:** من ١٥ لـ ٢٠ دقيقة أول مرة. **اللي هتحتاجه:** Power BI Desktop (مجاني من Microsoft Store) وملف `excel/Saudi_Delivery_Mini_ERP_Pro.xlsx`.

---

## ١) حمّل البرنامج وافتح الملف

1. نزّل **Power BI Desktop** من Microsoft Store، وافتحه.
2. من الشاشة اللي بتظهرلك اختار **Get data** (أو من القايمة فوق: **Home ← Get data**).
3. اختار **Excel** ← **Connect** ← روّح لمكان ملف `Saudi_Delivery_Mini_ERP_Pro.xlsx` واختاره ← **Open**.
4. هتفتح نافذة فيها أسماء الشيتات. علّم على الـ ١٣ شيت دول بس (سيب `HOME` و`README` و`Executive_Dashboard` و`Data_Dictionary` من غير تعليم):

   `Customers` · `Drivers` · `Vehicles` · `Accounts` · `Orders` · `COD` · `Revenue` · `Expenses` · `Fuel` · `Maintenance` · `Invoices` · `Driver_Settlements` · `Journal_Entries`

5. اضغط **Load**. هتلاقي الـ ١٣ جدول ظهرت في العمود اليمين.

## ٢) ظبط أنواع الأعمدة (خطوة اختيارية بس بتوفر عليك وقت)

لو سبتها زي ما هي، التواريخ هتتشال كـ Date/Time وممكن تتعبك في الرسم. عشان تظبطها من الأول:

1. **Home ← Transform data**.
2. من العمود اليمين اختار الجدول الأول (`Customers`)، وبعدين **Home ← Advanced Editor**.
3. امسح اللي في النافذة كلها، والصق كود `Customers` من ملف `FASTREACH_PowerQuery_Load.pq`، واضغط **Done**.
4. غيّر اسم الاستعلام في العمود اليمين ليكون `Customers` بالظبط.
5. كرر نفس الحاجة مع باقي الجداول (كل جدول ليه بلوك باسمه في نفس الملف).

**قبل ما تبدأ:** اعمل استعلام المسار الأول (بلوك `00` في نفس الملف) — اسمه `ExcelPath`، وفيه سطر واحد فيه مسار الملف. عدّل المسار لمكان الملف عندك، وباقي الاستعلامات هتستخدمه لوحدها.

لما تخلص: **Home ← Close & Apply**.

## ٣) اعمل جدول التاريخ (Calendar)

1. **Modeling ← New table**.
2. الصق بلوك `00. CALENDAR` من ملف `FASTREACH_DAX_Measures.dax` (من `Calendar =` لآخر السطر).
3. اضغط Enter.
4. بعد كده: علّم على الجدول `Calendar` في العمود اليمين ← كليك يمين ← **Mark as date table** ← اختار عمود `Date` ← OK.

## ٤) اعمل العلاقات

روّح لـ **Model view** (أيقونة المخطط على الشمال)، واسحب من العمود اللي على الشمال للعمود اللي على اليمين:

| من (الطرف الواحد) | إلى (الطرف المتكرر) |
|---|---|
| `Customers[CustomerID]` | `Orders[CustomerID]` |
| `Drivers[DriverID]` | `Orders[DriverID]` |
| `Vehicles[VehicleID]` | `Orders[VehicleID]` |
| `Orders[OrderID]` | `COD[OrderID]` |
| `Orders[OrderID]` | `Revenue[OrderID]` |
| `Drivers[DriverID]` | `Driver_Settlements[DriverID]` |
| `Vehicles[VehicleID]` | `Fuel[VehicleID]` |
| `Vehicles[VehicleID]` | `Maintenance[VehicleID]` |
| `Customers[CustomerID]` | `Invoices[CustomerID]` |
| `Calendar[Date]` | `Orders[OrderDate]` |
| `Calendar[Date]` | `COD[Date]` |
| `Calendar[Date]` | `Revenue[Date]` |
| `Calendar[Date]` | `Expenses[Date]` |
| `Calendar[Date]` | `Fuel[Date]` |
| `Calendar[Date]` | `Maintenance[Date]` |
| `Calendar[Date]` | `Invoices[InvoiceMonth]` |
| `Calendar[Date]` | `Driver_Settlements[Month]` |
| `Calendar[Date]` | `Journal_Entries[Date]` |

كل العلاقات **One to many** واتجاه الفلتر **Single** (سيبها زي ما البرنامج بيعملها). متعملش أي علاقة في الاتجاهين.

## ٥) اعمل المقاييس (Measures)

في ملف `FASTREACH_DAX_Measures.dax` كل مقياس مكتوب لوحده. الطريقة:

1. روّح **Report view**.
2. **Home ← New measure**.
3. الصق مقياس واحد بس (من أول اسمه لحد آخر سطر فيه)، واضغط **Enter**.
4. كرر لكل مقياس. اسم المقياس هو أول سطر في البلوك.

نصيحة: قبل ما تبدأ، اعمل جدول فاضي تجمّع فيه المقاييس كلها — **Home ← Enter data** ← سمّي الجدول `_Measures` ← **Load**، وبعدها اعمل كل المقاييس جوّاه. كده مش هتتلخبط مع جداول البيانات.

**الترتيب مهم:** ابدأ بمقاييس `01` (المبيعات والأوردرات) لأن المقاييس اللي بعدها بتستخدمها.

## ٦) ركّب التصميم

1. **View ← Themes ← Browse for themes** ← اختار `FASTREACH_PowerBI_Theme.json`.
2. ابنِ الصفحات السبع بالترتيب اللي في `FASTREACH_PowerBI_Build_Spec.txt`: التنفيذية، الأوردرات والتشغيل، أداء السواقين، الأسطول، المالية، الـ COD، العملاء.
3. في كل صفحة: كروت الـ KPI فوق، والرسومات تحتها، والـ Slicers في شريط واحد أفقي (التاريخ، المدينة، نوع العربية، العميل، السواق، حالة الأوردر).
4. **File ← Save as** ← سمّيه `FASTREACH.pbix`.

## ٧) تأكد إن الأرقام صح

بعد ما تخلص، حط الكروت دي على صفحة واقارن بالأرقام اللي تحت. لو ظهرت زي ما هي، يبقى الملف مبني صح:

| المؤشر | الرقم الصح |
|---|---|
| Total Orders | 1,200 |
| Delivered | 780 |
| Success Rate | 65.0% |
| Total Revenue | 22,589.60 |
| Total Expenses | 865,688.00 |
| Net Profit | -843,098.40 |
| Pending COD | 84,740.00 |
| Average Delivery Time | 41.7 دقيقة |

لو رقم منهم مختلف: اتأكد إن علاقات `Calendar` متعملة، وإن `Calendar` معلّم كـ Date table، وإن مفيش فلتر على الصفحة بيأثر على الكارت.

فيه كمان مقاييس جاهزة تحت اسم `QA ...` (زي `QA Status Split` و`QA COD Split`) — حطها في كارت، لو كتبت `OK` يبقى الجداول متطابقة.

## ملاحظة على الأرقام

الملف بيعرض الخسارة زي ما هي (`-843,098`) لأن شيت `Revenue` بيسجّل رسوم التوصيل بس، وقيمة الأوردر نفسها موجودة في شيت `Orders` ومش متسجلة كإيراد. عشان تشوف القراءة التانية، فيه مقياس جاهز اسمه `Profit If Order Value Counted` — حطه جنب `Net Profit` واعرض الاتنين. ده مش خطأ في التقرير، ده فرق في طريقة تسجيل الإيراد، والأفضل إنه يبان بدل ما يتخبى.
