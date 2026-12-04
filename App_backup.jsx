import { useState, useRef, useEffect } from 'react'
import * as XLSX from 'xlsx'
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, PieChart, Pie, Cell } from 'recharts'
import { Pie as ChartPie } from 'react-chartjs-2'
import { Chart as ChartJS, CategoryScale, LinearScale, BarElement, Title, Tooltip as ChartTooltip, Legend as ChartLegend, ArcElement } from 'chart.js'
import jsPDF from 'jspdf'
import 'jspdf-autotable'
ChartJS.register(CategoryScale, LinearScale, BarElement, Title, ChartTooltip, ChartLegend, ArcElement)

const admins = [
  {email: "basillgw@gmail.com", password: "Basil@2026", name: "باسل ناجي - ر. مبرمجين اقدم"},
  {email: "mahmood@gmail.com", password: "Mahmood@2026", name: "هشام"}
]

const STORAGE_KEY = "retirement_employees_basra_final_v15"
const LEGACY_STORAGE_KEY = "retirees_final"
const DESIGNER_SIGNATURE = "Designed by Programmer Basil Naji"
const PRINTER_NAME = "المبرمج محمود"

const hasMartyrExtension = (adminOrder) => {
  if(!adminOrder) return false
  const text = String(adminOrder).toLowerCase()
  return !["لا", "لا يوجد", "لا يوجد تمديد", "no", "none", "0", "-", "--"].includes(text)
}

const parseDate = (dateStr) => {
  if(!dateStr) return null
  dateStr = String(dateStr).trim()

  // اذا كان رقم من الاكسل
  if(!isNaN(dateStr) && dateStr.length > 4){
    const excelDate = new Date(Math.round((parseInt(dateStr) - 25569) * 86400 * 1000));
    if(!isNaN(excelDate)) return excelDate
  }

  let d = new Date(dateStr)
  if(!isNaN(d)) return d

  const parts = dateStr.split(/[/-]/)
  if(parts.length === 3){
    const y = parseInt(parts[0].length === 4? parts[0] : parts[2])
    const m = parseInt(parts[0].length === 4? parts[1] : parts[0]) - 1
    const day = parseInt(parts[0].length === 4? parts[2] : parts[1])
    d = new Date(y, m, day)
  }
  return isNaN(d)? null : d
}

const predictRetirement = (birthDate) => {
  if (!birthDate) return null
  const retirementDate = new Date(birthDate)
  retirementDate.setFullYear(retirementDate.getFullYear() + 60)
  return retirementDate
}

const getExtensionYears = (_duration, adminOrder) => {
  return hasMartyrExtension(adminOrder) ? 5 : 0
}

const applyExtension = (retirementDate, adminOrder, duration, hasSuppliedDate = false) => {
  const extensionYears = getExtensionYears(duration, adminOrder)
  if (!retirementDate || hasSuppliedDate || extensionYears <= 0) return retirementDate
  const extendedDate = new Date(retirementDate)
  extendedDate.setFullYear(extendedDate.getFullYear() + extensionYears)
  return extendedDate
}

const formatDate = (d) =>!d? "-" : `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}`
const toInputDate = (value) => {
  const date = parseDate(value)
  return date ? `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}` : ""
}
const get = (row, names) => { for(let n of names) if(row[n]!== undefined && String(row[n]).trim()) return String(row[n]).trim(); return "" }
const getNumber = (value) => {
  const number = Number(String(value || '').replace(/[٠-٩]/g, digit => String('٠١٢٣٤٥٦٧٨٩'.indexOf(digit))))
  return Number.isFinite(number) ? number : 0
}

const formatRecordId = (value, fallback) => {
  const number = getNumber(value) || fallback
  return number > 0 && number <= 9999 ? String(number).padStart(4, '0') : String(fallback).padStart(4, '0')
}

const trainBinaryModel = (_data) => {
  const relations = ["شهيد", "اب شهيد", "اخ شهيد", "ابن شهيد"]
  return relation => relations.some(r => String(relation || '').includes(r)) ? 1 : 0
}

const getServiceDuration = (hireDate, retirementDate) => {
  const start = parseDate(hireDate)
  const end = parseDate(retirementDate)
  if (!start || !end || end < start) return "-"

  let years = end.getFullYear() - start.getFullYear()
  let months = end.getMonth() - start.getMonth()
  let days = end.getDate() - start.getDate()
  if (days < 0) {
    months -= 1
    const previousMonth = new Date(end.getFullYear(), end.getMonth(), 0)
    days += previousMonth.getDate()
  }
  if (months < 0) {
    years -= 1
    months += 12
  }
  return `${days} يوم، ${months} شهر، ${years} سنة`
}

const formatRemainingTime = (daysLeft) => {
  if(daysLeft <= 0) return "تقاعد"
  if(daysLeft >= 365) {
    const years = Math.floor(daysLeft / 365)
    const days = daysLeft % 365
    return days > 0? `${years} سنة و ${days} يوم` : `${years} سنة`
  }
  return `${daysLeft} يوم`
}

const getRetirementAlert = (retirementDate) => {
  if(!retirementDate || retirementDate === "########") return ""
  const diffDays = Math.ceil((new Date(retirementDate) - new Date()) / (1000 * 60 * 60 * 24))
  if(diffDays <= 0) return "retired"
  if(diffDays <= 90) return "alert-red"
  if(diffDays <= 365) return "alert-yellow"
  return ""
}

const cleanAndFillData = (data) => {
  return data.map((emp, index) => {
    const employeeNumber = get(emp, ["رقم الموظف", "employeeNumber"])
    const name = get(emp, ["اسم الموظف", "الاسم", "name"])
    const fingerprint = get(emp, ["رقم البصمة", "رقم البصيخان", "fingerprint"])
    const department = get(emp, ["القسم", "department"])
    const section = get(emp, ["الشعبة", "section"])
    const birthDate = get(emp, ["تاريخ الولادة", "تاریخ الولادة", "تاريخ الميلاد", "birthDate"])
    const age = get(emp, ["العمر", "Age", "age"])
    const hireDate = get(emp, ["تاريخ التعيين", "hireDate"])
    const retirementDate = get(emp, ["تاريخ التقاعد", "retirementDate"])
    const serviceYears = get(emp, ["مدة خدمة", "خدمة", "سنوات الخدمة", "serviceYears"])
    const extensionDate = get(emp, ["تاريخ التمديد", "تاریخ التمدید", "تاريخ التمديد امر اداري", "extensionDate"])
    const extensionDuration = get(emp, ["مدة التمديد", "extensionDuration"])
    const adminOrder = get(emp, ["امر اداري", "تمديد", "extension", "صلة القرابة للشهيد", "Relation"]) || "لا"
    const jobTitle = get(emp, ["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "المسمى الوظيفي", "jobTitle"])
    const phone = get(emp, ["رقم الهاتف", "الهاتف", "phone"])
    const sourceId = get(emp, ["ID", "id"])
    const recordId = formatRecordId(sourceId, index + 1)
    emp = {
      ...emp,
      id: sourceId || `employee-${Date.now()}-${index}`,
      recordId,
      employeeNumber,
      name,
      fingerprint,
      department,
      section,
      birthDate,
      age: getNumber(age),
      hireDate,
      retirementDate,
      serviceYears: getNumber(serviceYears),
      extensionDate,
      extensionDuration,
      adminOrder,
      jobTitle,
      phone,
      "اسم الموظف": name,
      "رقم البصمة": fingerprint,
      "رقم الموظف": employeeNumber,
      "ID": recordId,
      "القسم": department,
      "الشعبة": section,
      "تاريخ الولادة": birthDate,
      "تاريخ الميلاد": birthDate,
      "العمر": getNumber(age),
      "تاريخ التعيين": hireDate,
      "تاريخ التقاعد": retirementDate,
      "مدة خدمة": getNumber(serviceYears),
      "سنوات الخدمة": getNumber(serviceYears),
      "تاريخ التمديد": extensionDate,
      "مدة التمديد": extensionDuration,
      "العنوان الوظيفي": jobTitle,
      "رقم الهاتف": phone,
      "امر اداري": adminOrder,
    }
    if(!get(emp,["القسم"])) emp["القسم"] = "غير محدد"
    // توحيد العنوان الوظيفي مع اسم العمود المستخدم في العرض والحساب.
    if(!get(emp,["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "المسمى الوظيفي"])) {
      emp["العنوان الوظيفي"] = "غير محدد"
    } else {
      // اذا لقاه باسم ثاني انقله للاسم الموحد
      emp["العنوان الوظيفي"] = get(emp,["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "المسمى الوظيفي"])
    }
    
    return emp
  }).filter((v,i,a)=>a.findIndex(t=>{
    const tKey = get(t,["رقم البصمة"]) || t.id
    const vKey = get(v,["رقم البصمة"]) || v.id
    return tKey === vKey
  })===i)
  .sort((a,b)=> get(a,["اسم الموظف","الاسم"]).localeCompare(get(b,["اسم الموظف","الاسم"]),'ar'))
}

const loadStoredEmployees = () => {
  try {
    const current = JSON.parse(localStorage.getItem(STORAGE_KEY) || "null")
    const legacy = JSON.parse(localStorage.getItem(LEGACY_STORAGE_KEY) || "null")
    const stored = Array.isArray(current) && current.length ? current : legacy
    return Array.isArray(stored) ? cleanAndFillData(stored) : []
  } catch {
    return []
  }
}

const calculateRetirement = (emp) => {
  const recordId = get(emp, ["ID", "recordId"]) || "----"
  const name=get(emp,["اسم الموظف","الاسم"])
  const id=get(emp,["رقم البصمة","رقم البصيخان"])
  const dept=get(emp,["القسم"])
  const birthStr=get(emp,["تاريخ الولادة", "تاریخ الولادة", "تاريخ الميلاد"])
  const hireStr=get(emp,["تاريخ التعيين","hireDate"])
  const adminOrder=get(emp,["امر اداري"])
  const extensionDuration=get(emp,["مدة التمديد", "extensionDuration"])
  const jobTitle=get(emp,["العنوان الوظيفي","الوظيفة","Title"])
  const phone=get(emp,["رقم الهاتف","الهاتف"])
  const birth=parseDate(birthStr)
  const suppliedRetirementDate = parseDate(get(emp, ["تاريخ التقاعد", "تاریخ التقاعد", "retirementDate"]))
  const today=new Date()

  if(!birth) return {recordId,name,id,dept,jobTitle,phone,age:0,ageGroup:"-",newDate:"-",originalDate:"-",status:"-",daysLeft:9999,remainingText:"-",binaryPrediction:"غير متاح",alertColor:"white",alertType:"",alertText:"",birthDate:"-",birthRaw:birthStr,hireDate:formatDate(parseDate(hireStr)),serviceDuration:getServiceDuration(hireStr, suppliedRetirementDate),adminOrder,hasExtension:false}

  let age=today.getFullYear()-birth.getFullYear()
  if(today.getMonth()<birth.getMonth() || (today.getMonth()===birth.getMonth() && today.getDate()<birth.getDate())) age--
  let ageGroup=age<50?"أقل من 50":age<=55?"50-55":age<=60?"55-60":"60+"

  const original = predictRetirement(birth)

  const extensionYears = getExtensionYears(extensionDuration, adminOrder)
  const final = suppliedRetirementDate || applyExtension(original, adminOrder, extensionDuration)

  const status=final<=today?"متقاعد":"بالخدمة"
  const daysLeft=Math.ceil((final-today)/(1000*60*60*24))
  const remainingText = formatRemainingTime(daysLeft)
  const binaryPrediction = daysLeft > 0 && daysLeft <= 365 ? "نعم" : "لا"

  let alertColor="white", alertType="", alertText=""
  if(daysLeft<=30&&daysLeft>0){alertColor="#FFCDD2"; alertType="red"; alertText="حرج - اقل من شهر"}
  else if(daysLeft<=90&&daysLeft>0){alertColor="#FFECB3"; alertType="orange"; alertText="تنبيه - اقل من 3 شهور"}
  else if(daysLeft<=365&&daysLeft>0){alertColor="#FFF9C4"; alertType="yellow"; alertText="قريب - اقل من سنة"}

  return {recordId,name,id,dept,jobTitle,phone,age,ageGroup,newDate:formatDate(final),originalDate:formatDate(original),status,daysLeft,remainingText,binaryPrediction,alertColor,alertType,alertText,birthDate:formatDate(birth),birthRaw:birthStr,hireDate:formatDate(parseDate(hireStr)),serviceDuration:getServiceDuration(hireStr, final),adminOrder,extensionDuration,extensionYears,hasExtension: extensionYears > 0}
}

function App() {
  const [loggedIn,setLoggedIn]=useState(false)
  const [page,setPage]=useState("login")
  const [showChart,setShowChart]=useState(false)
  const [currentUser,setCurrentUser]=useState(() => localStorage.getItem("current_user") || "")
  const [users,setUsers]=useState(() => {
    try {
      const stored = JSON.parse(localStorage.getItem("users_list") || "null")
      return Array.isArray(stored) && stored.length ? stored : ["المدير", "محاسب", "موارد بشرية"]
    } catch {
      return ["المدير", "محاسب", "موارد بشرية"]
    }
  })
  const [employees,setEmployees]=useState(() => {
    return loadStoredEmployees()
  })
  const [tableKey,setTableKey]=useState(0)
  const [searchTerm,setSearchTerm]=useState("")
  const [deptFilter,setDeptFilter]=useState("")
  const [showRetiredOnly,setShowRetiredOnly]=useState(false)
  const [email,setEmail]=useState("")
  const [password,setPassword]=useState("")
  const [showForm,setShowForm]=useState(false)
  const [editIndex,setEditIndex]=useState(null)
  const [editingId,setEditingId]=useState(null)
  const [editData,setEditData]=useState({})
  const [analysisReport,setAnalysisReport]=useState(null)
  const [selectedRows,setSelectedRows]=useState([])
  const [deletedBackup,setDeletedBackup]=useState(null)
  const [showUndo,setShowUndo]=useState(false)
  const [importMsg,setImportMsg]=useState("")
  const [showAddModal,setShowAddModal]=useState(false)
  const [newUser,setNewUser]=useState({name:""})
  const storageReady = true
  const [formData,setFormData]=useState({name:"",id:"",dept:"",birthDate:"",adminOrder:"لا",jobTitle:"",phone:""})
  const fileInputRef=useRef(null)
  const undoTimerRef = useRef(null)

  useEffect(() => {
    document.title = "نظام إدارة المتقاعدين"
  }, [])

  // فلترة الجدول
  const filtered = (() => {
  let d = employees

  if (showRetiredOnly) {
    d = d.filter(e => calculateRetirement(e).status === "متقاعد")
  }
  if (searchTerm) {
    const normalizeSearch = value => String(value || '')
      .replace(/[٠-٩]/g, digit => String('٠١٢٣٤٥٦٧٨٩'.indexOf(digit)))
      .trim()
      .toLowerCase()
    const query = normalizeSearch(searchTerm)
    d = d.filter(e => {
      const calculated = calculateRetirement(e)
      const recordId = calculated.recordId
      const fingerprint = get(e, ["رقم البصمة", "رقم البصيخان", "fingerprint"])
      const searchableValues = [
        recordId,
        fingerprint,
        calculated.name,
        calculated.dept,
        calculated.jobTitle,
        calculated.phone,
        get(e, ["رقم الموظف", "employeeNumber"]),
        get(e, ["الشعبة", "section"]),
        get(e, ["امر اداري", "تمديد", "extension", "صلة القرابة للشهيد", "Relation"]),
      ]
      return searchableValues
        .some(value => normalizeSearch(value).includes(query))
    })
  }
  if (deptFilter) {
    d = d.filter(e => calculateRetirement(e).dept === deptFilter)
  }

  return d
})()

// 2. الحفظ بالـ localStorage
useEffect(() => {
  if (storageReady) {
    const serialized = JSON.stringify(employees)
    localStorage.setItem(STORAGE_KEY, serialized)
    localStorage.setItem(LEGACY_STORAGE_KEY, serialized)
  }
}, [employees, storageReady])

useEffect(() => {
  localStorage.setItem("users_list", JSON.stringify(users))
  if (currentUser) localStorage.setItem("current_user", currentUser)
}, [users, currentUser])

// التحليل الذكي
const runSmartAnalysis = async () => {
    const cleaned = cleanAndFillData(employees)
    setEmployees(cleaned)
    const retiringSoonList = cleaned.filter(e=>{const c=calculateRetirement(e); return c.daysLeft<=180 && c.daysLeft>0})
    const withExtensionList = cleaned.filter(e=>calculateRetirement(e).hasExtension)
    const retiredList = cleaned.filter(e=>calculateRetirement(e).status==="متقاعد")
    const activeList = cleaned.filter(e=>calculateRetirement(e).status==="بالخدمة")
    const total = cleaned.length
    const denominator = total || 1
    const chartData = { labels: [`سيتقاعد خلال 6 شهور ${((retiringSoonList.length/denominator)*100).toFixed(1)}%`, `مشمولين بالتمديد ${((withExtensionList.length/denominator)*100).toFixed(1)}%`, `متقاعدين ${((retiredList.length/denominator)*100).toFixed(1)}%`, `غير متقاعدين ${((activeList.length/denominator)*100).toFixed(1)}%`], datasets: [{ data: [retiringSoonList.length, withExtensionList.length, retiredList.length, activeList.length], backgroundColor: ['#FFA726', '#9C27B0', '#f44336', '#4CAF50'] }] }
    const retirementStatusChartData = {
      labels: [`المتقاعدون ${((retiredList.length/denominator)*100).toFixed(1)}%`, `بالخدمة ${((activeList.length/denominator)*100).toFixed(1)}%`],
      datasets: [{
        data: [retiredList.length, activeList.length],
        backgroundColor: ['#f44336', '#4CAF50'],
      }],
    }
    setAnalysisReport({total, retiringSoon: retiringSoonList.length, withExtension: withExtensionList.length, retired: retiredList.length, retiringSoonList, withExtensionList, chartData, retirementStatusChartData})
    setShowChart(true)
}

  const handleExportPDF = async () => {
  if(!analysisReport){alert("شغل التحليل الذكي اولاً"); return}
  const doc = new jsPDF()

  // انتظر تحميل الشعار حتى لا يتوقف التصدير قبل إنشاء الملف.
  try {
    const img = await new Promise((resolve, reject) => {
      const image = new Image()
      image.onload = () => resolve(image)
      image.onerror = reject
      image.src = '/logo.png'
    })
    doc.addImage(img, 'PNG', 170, 10, 25, 25)
    doc.addImage(img, 'PNG', 10, 10, 25, 25)
  } catch {
    // يستمر التصدير حتى عند عدم توفر الشعار.
  }

  doc.setFontSize(18)
  doc.text("نظام إدارة المتقاعدين", 105, 15, {align: "center"})
  doc.setFontSize(12)
  doc.text(`تم سحب التقرير بواسطة ${PRINTER_NAME}`, 105, 22, {align: "center"})
  doc.text(`تاريخ الطباعة: ${formatDate(new Date())}`, 105, 29, {align: "center"})

  const tableData = analysisReport.retiringSoonList.map(e=>{
    const c = calculateRetirement(e);
    return [c.name, c.id, c.dept, c.birthDate, c.newDate, c.remainingText]
  })

  doc.autoTable({
    startY: 40,
    head: [['الاسم', 'رقم البصمة', 'القسم', 'تاريخ الميلاد', 'تاريخ التقاعد', 'المدة المتبقية']],
    body: tableData,
    styles: {font: 'helvetica', halign: 'center'}
  })
  doc.save("تقرير_التحليل_الذكي.pdf")
}

  const handleBackToTable = () => {
    setShowChart(false)
    setAnalysisReport(null)
  }

  const handleLogin=(e)=>{e.preventDefault(); const admin=admins.find(a=>a.email===email&&a.password===password); if(admin){setLoggedIn(true);setCurrentUser(admin.name);setPage("employees")}else alert("الإيميل أو كلمة السر خطأ")}
  const handleLogout=()=>{setLoggedIn(false);setPage("login");setEmail("");setPassword("")}
  const handleAddUser = () => {
    const name = newUser.name.trim()
    if(!name) return alert("ادخل اسم المستخدم")
    if(users.includes(name)) return alert("المستخدم موجود مسبقا")
    setUsers([...users, name])
    setCurrentUser(name)
    setNewUser({name:""})
    setShowAddModal(false)
  }
  const handleSwitchUser = (e) => setCurrentUser(e.target.value)

  const handleSave=()=>{
    if(!formData.name ||!formData.id ||!formData.birthDate){ alert("الرجاء ملء الاسم ورقم البصمة وتاريخ الميلاد"); return }
    const newEmp={"اسم الموظف":formData.name,"رقم البصمة":formData.id,"القسم":formData.dept,"تاريخ الميلاد":formData.birthDate,"امر اداري":formData.adminOrder,"العنوان الوظيفي":formData.jobTitle,"رقم الهاتف":formData.phone};
    if(editIndex!==null){ const updated=[...employees]; updated[editIndex]=newEmp; setEmployees(cleanAndFillData(updated)); alert("تم التعديل بنجاح") } else{ setEmployees(cleanAndFillData([...employees,newEmp])); alert("تمت الاضافة بنجاح") }
    setShowForm(false); setEditIndex(null); setFormData({name:"",id:"",dept:"",birthDate:"",adminOrder:"لا",jobTitle:"",phone:""})
  }

  const handleEditRow = (emp) => {
    setEditingId(emp.id)
    setEditData({
      ...emp,
      recordId: emp.id,
      name: get(emp, ["اسم الموظف", "الاسم", "name"]),
      id: get(emp, ["رقم البصمة", "رقم البصيخان", "fingerprint", "id"]),
      department: get(emp, ["القسم", "department"]),
      birthDate: toInputDate(get(emp, ["تاريخ الميلاد", "تاريخ الولادة", "birthDate"])),
      hireDate: toInputDate(get(emp, ["تاريخ التعيين", "hireDate"])),
      retirementDate: toInputDate(get(emp, ["تاريخ التقاعد", "retirementDate"])),
    })
  }

  const handleSaveEdit = () => {
    const originalEmployee = employees.find(employee => employee.id === editingId)
    if (!originalEmployee) return

    const updated = {
      ...editData,
      id: originalEmployee.id,
      name: editData.name || "",
      fingerprint: editData.id || "",
      department: editData.department || "",
      birthDate: editData.birthDate || "",
      hireDate: editData.hireDate || "",
      retirementDate: editData.retirementDate || "",
      "اسم الموظف": editData.name || "",
      "رقم البصمة": editData.id || "",
      "القسم": editData.department || "",
      "تاريخ الميلاد": editData.birthDate || "",
      "تاريخ التعيين": editData.hireDate || "",
      "تاريخ التقاعد": editData.retirementDate || "",
    }
    const nextEmployees = employees.map(employee => employee.id === editingId ? updated : employee)
    setEmployees(nextEmployees)
    const serialized = JSON.stringify(nextEmployees)
    localStorage.setItem(STORAGE_KEY, serialized)
    localStorage.setItem(LEGACY_STORAGE_KEY, serialized)
    setEditingId(null)
    setEditData({})
  }

  const handleEditChange = (e) => {
    setEditData({ ...editData, [e.target.name]: e.target.value })
  }

  const handleImportExcel = (e) => {
    const file = e.target.files[0]
    if(!file) return

    const reader = new FileReader()
    reader.onload = (evt) => {
      const workbook = XLSX.read(evt.target.result, {type: 'array'})
      const worksheet = workbook.Sheets[workbook.SheetNames[0]]
      const jsonData = XLSX.utils.sheet_to_json(worksheet, {defval: "", raw: false})

      const model = trainBinaryModel(jsonData)
      const formatted = jsonData.map(row => {
        const rawBirthDate = row["تاريخ الولادة"] || row["تاریخ الولادة"] || row["تاريخ الميلاد"] || row.birthDate || ""
        const birthDate = rawBirthDate === "########" ? "" : rawBirthDate
        const hireDateValue = row["تاريخ التعيين"] || ""
        const retirementDateValue = row["تاريخ التقاعد"] || row["تاریخ التقاعد"] || ""
        const extensionDateValue = row["تاريخ التمديد"] || row["تاریخ التمدید"] || row["تاريخ التمديد امر اداري"] || ""
        const hireDate = ["########", "#######"].includes(hireDateValue) ? "" : hireDateValue
        const retirementDate = ["########", "#######"].includes(retirementDateValue) ? "" : retirementDateValue
        const extensionDate = ["########", "#######"].includes(extensionDateValue)
          ? ""
          : extensionDateValue
        const name = row["اسم الموظف"] || row.name || ""
        const fingerprint = row["رقم البصمة"] || row.fingerprint || row.id || ""
        const department = row["القسم"] || row.department || ""
        const jobTitle = row["العنوان الوظيفي"] || row["العنوان الوظیفي"] || row.jobTitle || ""
        const phone = row["رقم الهاتف"] || row["الهاتف"] || row.phone || ""
        const relation = row["صلة القرابة للشهيد"] || row.Relation || ""
        const prediction = model(relation)

        return {
          ...row,
          id: row["ID"] || `employee-${Date.now()}-${Math.random().toString(36).slice(2)}`,
          fingerprint,
          employeeNumber: row["رقم الموظف"] || "",
          name,
          jobTitle,
          department,
          section: row["الشعبة"] || "",
          birthDate,
          age: getNumber(row["العمر"]),
          hireDate,
          retirementDate,
          serviceYears: getNumber(row["مدة خدمة"] || row["خدمة"] || row["سنوات الخدمة"]),
          extensionDate,
          extensionDuration: row["مدة التمديد"] || "",
          "اسم الموظف": name,
          "رقم البصمة": fingerprint,
          "القسم": department,
          "العنوان الوظيفي": jobTitle,
          "تاريخ الميلاد": birthDate,
          "تاريخ التعيين": hireDate,
          "تاريخ التقاعد": retirementDate,
          "سنوات الخدمة": getNumber(row["مدة خدمة"] || row["خدمة"] || row["سنوات الخدمة"]),
          "رقم الهاتف": phone,
          "صلة القرابة للشهيد": relation,
          "امر اداري": prediction === 1 ? "نعم" : (row["امر اداري"] || row["تمديد"] || row.extension || "لا")
        }
      }).filter(row => row.name)

      const cleaned = cleanAndFillData(formatted)
      setEmployees(cleaned)
      setTableKey(Date.now())
      setImportMsg(`تم استيراد ${cleaned.length} موظف`)
    }

    reader.readAsArrayBuffer(file)
    e.target.value = null
  }

const handleExportExcel = () => {
  if(employees.length === 0) return alert("لا توجد بيانات")
  
  const exportData = employees.map(emp => ({
    "ID": emp.recordId || get(emp, ['ID', 'recordId']), "رقم البصمة": emp.fingerprint, "اسم الموظف": emp.name,
    "القسم": emp.department, "العمر": emp.age, "تاريخ التعيين": emp.hireDate, "تاريخ التقاعد": emp.retirementDate
  }))

  const ws = XLSX.utils.json_to_sheet(exportData)
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, "الموظفين")
  XLSX.writeFile(wb, `المتقاعدين.xlsx`)
}

const handleDelete = (id) => {
  if(window.confirm("متأكد تريد تحذف هذا الموظف؟")){
    setDeletedBackup({employees})
    setShowUndo(true)
    setEmployees(employees.filter(emp => emp.id !== id))
    window.clearTimeout(undoTimerRef.current)
    undoTimerRef.current = window.setTimeout(() => setShowUndo(false), 10000)
  }
}

const handleDeleteMultiple = () => {
  if (!selectedRows.length || !window.confirm("متأكد تريد حذف الموظفين المحددين؟")) return
  setDeletedBackup({employees})
  setShowUndo(true)
  setEmployees(employees.filter(emp => !selectedRows.includes(emp.id)))
  setSelectedRows([])
  window.clearTimeout(undoTimerRef.current)
  undoTimerRef.current = window.setTimeout(() => setShowUndo(false), 10000)
}

const toggleSelectedRow = (id) => {
  setSelectedRows(rows => rows.includes(id) ? rows.filter(rowId => rowId !== id) : [...rows, id])
}

const toggleAllVisibleRows = (checked) => {
  const visibleIds = filtered.map(employee => employee.id)
  setSelectedRows(rows => checked
    ? [...new Set([...rows, ...visibleIds])]
    : rows.filter(rowId => !visibleIds.includes(rowId)))
}

const handleUndo = () => {
  if (!deletedBackup) return
  setEmployees(deletedBackup.employees)
  setDeletedBackup(null)
  setShowUndo(false)
  window.clearTimeout(undoTimerRef.current)
}

const handlePrint = (scope, paperSize = 'A4', previewOnly = false) => {
  const rows = scope === 'selected'
    ? employees.filter(emp => selectedRows.includes(emp.id))
    : employees
  if (scope === 'selected' && rows.length === 0) {
    alert("حدد موظفًا واحدًا على الأقل للطباعة")
    return
  }

  const escapeHtml = value => String(value ?? '—')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;')
  const printColumns = [
    {label: 'ID', value: (emp, calc) => calc.recordId},
    {label: 'رقم البصمة', value: (emp, calc) => calc.id || get(emp, ['fingerprint', 'رقم البصمة'])},
    {label: 'الاسم', value: (emp, calc) => calc.name},
    {label: 'رقم الموظف', value: emp => get(emp, ['رقم الموظف', 'employeeNumber'])},
    {label: 'القسم', value: (emp, calc) => calc.dept},
    {label: 'الشعبة', value: emp => get(emp, ['الشعبة', 'section'])},
    {label: 'العنوان الوظيفي', value: (emp, calc) => calc.jobTitle},
    {label: 'الهاتف', value: (emp, calc) => calc.phone},
    {label: 'تاريخ الميلاد', value: (emp, calc) => calc.birthDate},
    {label: 'تاريخ التعيين', value: (emp, calc) => calc.hireDate},
    {label: 'العمر', value: (emp, calc) => calc.age},
    {label: 'مدة الخدمة', value: (emp, calc) => calc.serviceDuration},
    {label: 'تاريخ التقاعد', value: (emp, calc) => calc.newDate},
    {label: 'الحالة', value: (emp, calc) => calc.status},
    {label: 'المدة المتبقية', value: (emp, calc) => calc.remainingText},
    {label: 'التنبيه', value: (emp, calc) => calc.alertText || '—'},
    {label: 'تمديد', value: emp => get(emp, ['تمديد', 'extension', 'امر اداري']) || 'لا'},
    {label: 'مدة التمديد', value: emp => get(emp, ['مدة التمديد', 'extensionDuration'])},
  ]
  const headers = printColumns.map(column => `<th>${escapeHtml(column.label)}</th>`).join('')
  const body = rows.map(emp => {
    const calc = calculateRetirement(emp)
    return `<tr>${printColumns.map(column => `<td>${escapeHtml(column.value(emp, calc))}</td>`).join('')}</tr>`
  }).join('')
  const printWindow = window.open('', '_blank')
  if (!printWindow) return
  printWindow.document.write(`<html dir="rtl"><head><title>تقرير الموظفين</title><style>
    @page { size: ${paperSize} landscape; margin: 8mm; }
    * { box-sizing: border-box; }
    body { direction: rtl; font-family: Tahoma, Arial, sans-serif; margin: 0; color: #111; }
    .print-header { text-align: center; margin-bottom: 10px; }
    .print-logo { display: block; width: 72px; height: 72px; object-fit: contain; margin: 0 auto 4px; }
    h2 { margin: 0 0 4px; font-size: 18px; }
    .meta { text-align: center; font-size: 10px; margin-bottom: 8px; }
    table { width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 9px; }
    th { background: #00356f; color: #fff; font-weight: bold; }
    th, td { border: 1px solid #555; padding: 4px 3px; text-align: center; white-space: nowrap; overflow: hidden; }
    tr { page-break-inside: avoid; }
  </style></head><body><header class="print-header"><img class="print-logo" src="/logo.png" alt="شعار نظام إدارة المتقاعدين" onerror="this.style.display='none'"><h2>نظام إدارة المتقاعدين</h2><div class="meta">تم سحب التقرير بواسطة ${PRINTER_NAME} | عدد السجلات: ${rows.length} | تاريخ الطباعة: ${formatDate(new Date())}</div></header><table><thead><tr>${headers}</tr></thead><tbody>${body}</tbody></table></body></html>`)
  printWindow.document.close()
  printWindow.onload = () => {
    printWindow.focus()
    if (!previewOnly) printWindow.print()
  }
}

  const resetData = () => { if(confirm("مسح كل البيانات؟")){ localStorage.removeItem(STORAGE_KEY); localStorage.removeItem(LEGACY_STORAGE_KEY); window.location.reload() } }

  const getAgeChartData = () => {
    const total = employees.length || 1
    const ages = employees.map(employee => calculateRetirement(employee).age || Number(employee.age) || 0)
    const ranges = {
      '≤30': ages.filter(age => age <= 30).length,
      '31-40': ages.filter(age => age > 30 && age <= 40).length,
      '41-50': ages.filter(age => age > 40 && age <= 50).length,
      '51-60': ages.filter(age => age > 50 && age <= 60).length,
      '60+': ages.filter(age => age > 60).length,
    }

    return Object.keys(ranges).map(name => ({
      name,
      count: ranges[name],
      percent: ((ranges[name] / total) * 100).toFixed(1),
    }))
  }

  const getDeptChartData = () => {
    const total = employees.length || 1
    const departments = {}
    employees.forEach(employee => {
      const department = calculateRetirement(employee).dept || 'غير محدد'
      departments[department] = (departments[department] || 0) + 1
    })

    return Object.keys(departments).map(name => ({
      name,
      count: departments[name],
      percent: ((departments[name] / total) * 100).toFixed(1),
    }))
  }

  const ageData = getAgeChartData()
  const deptData = getDeptChartData()
  const COLORS = ['#0088FE', '#00C49F', '#FFBB28', '#FF8042', '#AF19FF']

  if(!loggedIn) return(
    <div style={{display:'flex',alignItems:'center',justifyContent:'center',minHeight:'100vh',background:'#F5F5F5'}}>
      <div style={{background:'white',padding:30,borderRadius:10,width:350,textAlign:'center',boxShadow:'0 4px 12px rgba(0,0,0,0.1)'}}>
        <img src="/logo.png" style={{width:100,marginBottom:10}} alt="Logo"/>
        <h3 style={{color:'black',fontWeight:'bold',marginBottom:20}}>نظام إدارة المتقاعدين</h3>
        <form onSubmit={handleLogin} style={{display:'flex',flexDirection:'column',gap:12}}>
          <input type="email" value={email} onChange={e=>setEmail(e.target.value)} placeholder="Email" required style={{padding:12,border:'1px solid #ccc',borderRadius:5}}/>
          <input type="password" value={password} onChange={e=>setPassword(e.target.value)} placeholder="Password" required style={{padding:12,border:'1px solid #ccc',borderRadius:5}}/>
          <button style={{padding:12,background:'#002D62',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>دخول</button>
        </form>
        <p style={{marginTop:20,fontSize:12,color:'#666'}}>{DESIGNER_SIGNATURE}</p>
      </div>
    </div>
  )

  return(
    <div className="app-container" style={{padding:12,direction:'rtl',background:'#F5F5F5',minHeight:'100vh',paddingBottom:70}}>
      <div className="app-main-header" style={{display:'flex',justifyContent:'space-between',alignItems:'center',background:'#002D62',color:'white',padding:'15px 25px',borderRadius:10,marginBottom:20}}>
        <div style={{display:'flex',alignItems:'center',gap:15}}><img src="/logo.png" style={{width:50,height:50}} alt="Logo"/><h2 style={{margin:0,color:'white',fontWeight:'bold'}}>نظام إدارة المتقاعدين - {currentUser}</h2></div>
        <div><button onClick={()=>setShowChart(true)} style={{marginLeft:10,padding:'8px 15px',background:'white',color:'#002D62',border:'none',borderRadius:5,cursor:'pointer'}}>تقرير التحليل الذكي</button><button onClick={handleLogout} style={{padding:'8px 20px',background:'white',color:'#002D62',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>تسجيل خروج</button></div>
      </div>
      <div className="user-switcher" style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap',background:'#fff',padding:10,borderRadius:8,marginBottom:15,boxShadow:'0 1px 4px rgba(0,0,0,0.08)'}}>
        <span><b>{currentUser || 'المدير'}</b></span>
        <div style={{display:'flex',alignItems:'center',gap:10}}>
          <select value={currentUser} onChange={handleSwitchUser} style={{padding:'7px 10px',borderRadius:5,border:'1px solid #ccc'}}>
            {!currentUser && <option value="">اختر المستخدم</option>}
            {users.map(user => <option key={user} value={user}>{user}</option>)}
          </select>
          <button onClick={()=>setShowAddModal(true)} style={{padding:'8px 14px',background:'#6c757d',color:'#fff',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>+ إضافة مستخدم</button>
        </div>
      </div>

      {page === "employees" && <div className="screenshot-alert-bar">
        <span><i className="alert-dot alert-dot-red" /> حرج</span>
        <b>|</b>
        <span><i className="alert-dot alert-dot-orange" /> تنبيه</span>
        <b>|</b>
        <span><i className="alert-dot alert-dot-yellow" /> قريب</span>
        <b>|</b>
        <span>الحفظ تلقائي</span>
      </div>}

      {showAddModal && (
        <div style={{position:'fixed',top:0,left:0,right:0,bottom:0,background:'rgba(0,0,0,0.5)',display:'flex',justifyContent:'center',alignItems:'center',zIndex:1100}}>
          <div style={{background:'#fff',padding:20,borderRadius:8,width:'min(350px, calc(100vw - 40px))',boxShadow:'0 5px 15px rgba(0,0,0,0.3)'}}>
            <h3 style={{marginTop:0}}>إضافة مستخدم جديد</h3>
            <input type="text" placeholder="اسم المستخدم" value={newUser.name} onChange={e=>setNewUser({...newUser,name:e.target.value})} style={{width:'100%',padding:8,border:'1px solid #ccc',borderRadius:4,boxSizing:'border-box'}} />
            <div style={{display:'flex',gap:10,justifyContent:'flex-end',marginTop:15}}>
              <button style={{padding:'8px 16px',background:'#28a745',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}} onClick={handleAddUser}>حفظ</button>
              <button style={{padding:'8px 16px',background:'#6c757d',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}} onClick={()=>{setShowAddModal(false);setNewUser({name:''})}}>إلغاء</button>
            </div>
          </div>
        </div>
      )}

      {showForm && (<div style={{position:'fixed',top:0,left:0,right:0,bottom:0,background:'rgba(0,0,0,0.5)',display:'flex',alignItems:'center',justifyContent:'center',zIndex:1000}}><div style={{background:'white',padding:20,borderRadius:10,width:400}}><h3>{editIndex!==null?'تعديل':'إضافة'} موظف</h3><input placeholder="الاسم" value={formData.name} onChange={e=>setFormData({...formData,name:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}/><input placeholder="رقم البصمة" value={formData.id} onChange={e=>setFormData({...formData,id:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}/><input placeholder="القسم" value={formData.dept} onChange={e=>setFormData({...formData,dept:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}/><input type="date" value={formData.birthDate} onChange={e=>setFormData({...formData,birthDate:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}/><input placeholder="العنوان الوظيفي" value={formData.jobTitle} onChange={e=>setFormData({...formData,jobTitle:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}/><input placeholder="الهاتف" value={formData.phone} onChange={e=>setFormData({...formData,phone:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}/><select value={formData.adminOrder} onChange={e=>setFormData({...formData,adminOrder:e.target.value})} style={{width:'100%',padding:8,marginBottom:10,border:'1px solid #ccc',borderRadius:5}}><option value="لا">لا يوجد تمديد</option><option value="نعم">مشمول بالتمديد</option></select><div style={{display:'flex',gap:10}}><button onClick={handleSave} style={{flex:1,padding:10,background:'#4CAF50',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>حفظ</button><button onClick={()=>{setShowForm(false);setEditIndex(null)}} style={{flex:1,padding:10,background:'#f44336',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>الغاء</button></div></div></div>)}

      {page==="employees" && !showChart && <div key={tableKey} className="employees-panel" style={{background:'white',padding:20,borderRadius:10,boxShadow:'0 2px 8px rgba(0,0,0,0.1)'}}>
        <div className="employees-toolbar" style={{display:'flex',gap:10,marginBottom:15,flexWrap:'wrap',alignItems:'center'}}>
          <button onClick={()=>{setShowForm(true);setEditIndex(null);setFormData({name:"",id:"",dept:"",birthDate:"",adminOrder:"لا",jobTitle:"",phone:""})}} style={{padding:'8px 15px',background:'#002D62',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>إضافة قيد جديد</button>
          <button onClick={runSmartAnalysis} style={{padding:'8px 15px',background:'#9C27B0',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>التحليل الذكي</button>
          <button onClick={()=>setShowRetiredOnly(!showRetiredOnly)} style={{padding:'8px 15px',background:showRetiredOnly?'#4CAF50':'#607D8B',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>{showRetiredOnly?'عرض الكل':'عرض المتقاعدين فقط'}</button>
          {selectedRows.length > 0 && <button onClick={handleDeleteMultiple} style={{padding:'8px 15px',background:'#D32F2F',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>حذف المحدد {selectedRows.length}</button>}
          {showUndo && <button onClick={handleUndo} style={{padding:'8px 15px',background:'#FF9800',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>تراجع عن الحذف 10ث</button>}
          <button onClick={()=>handlePrint('all', 'A4')} style={{padding:'8px 15px',background:'#607D8B',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>طباعة الكل A4</button>
          <button onClick={()=>handlePrint('all', 'A3')} style={{padding:'8px 15px',background:'#455A64',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>طباعة الكل A3</button>
          <button onClick={()=>handlePrint('all', 'A4', true)} style={{padding:'8px 15px',background:'#1976D2',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>معاينة الكل</button>
          {selectedRows.length > 0 && <button onClick={()=>handlePrint('selected', 'A4')} style={{padding:'8px 15px',background:'#795548',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>طباعة المحدد A4</button>}
          {selectedRows.length > 0 && <button onClick={()=>handlePrint('selected', 'A3')} style={{padding:'8px 15px',background:'#6D4C41',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>طباعة المحدد A3</button>}
          {selectedRows.length > 0 && <button onClick={()=>handlePrint('selected', 'A4', true)} style={{padding:'8px 15px',background:'#0288D1',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>معاينة المحدد</button>}
          <input placeholder="البحث بـ ID أو رقم البصمة أو الاسم" value={searchTerm} onChange={e=>setSearchTerm(e.target.value)} style={{padding:8,width:250,border:'1px solid #ccc',borderRadius:5}}/>
          <select value={deptFilter} onChange={e=>setDeptFilter(e.target.value)} style={{padding:8,border:'1px solid #ccc',borderRadius:5}}><option value="">كل الأقسام</option>{[...new Set(employees.map(e=>calculateRetirement(e).dept))].filter(Boolean).map(d=><option key={d}>{d}</option>)}</select>
          <button onClick={handleExportExcel} className="btn bg-green-600 text-white px-4 py-2 rounded cursor-pointer">
  تصدير Excel {selectedRows.length > 0? `(المحدد ${selectedRows.length})` : '(الكل)'}
</button>

          <button onClick={resetData} style={{padding:'8px 15px',background:'#f44336',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>إعادة تعيين</button>
          <label className="btn bg-blue-500 text-white px-4 py-2 rounded cursor-pointer" style={{padding:'8px 15px',background:'#2196F3',color:'white',borderRadius:5,cursor:'pointer'}}>
            استيراد CSV / Excel
            <input type="file" ref={fileInputRef} accept=".csv,.xlsx,.xls,text/csv" onChange={handleImportExcel} hidden />
          </label>
        </div>

        {importMsg && <div style={{background:'#C8E6C9',color:'#2E7D32',padding:10,borderRadius:5,marginBottom:10,textAlign:'center',fontWeight:'bold'}}>{importMsg}</div>}
        <div className="employees-table-wrapper" style={{overflowX:'auto',overflowY:'auto',maxHeight:500,border:'1px solid #ddd',borderRadius:8,width:'100%'}}>
          <table key={tableKey} className="retirement-table">
            <thead>
              <tr>
                <th>
                  <input
                    type="checkbox"
                    aria-label="تحديد كل الصفوف الظاهرة"
                    checked={filtered.length > 0 && filtered.every(employee => selectedRows.includes(employee.id))}
                    onChange={event => toggleAllVisibleRows(event.target.checked)}
                  />
                </th>
                <th>ID</th>
                <th>رقم البصمة</th>
                <th>اسم الموظف</th>
                <th>رقم الموظف</th>
                <th>القسم</th>
                <th>الشعبة</th>
                <th>العنوان الوظيفي</th>
                <th>الهاتف</th>
                <th>تاريخ الميلاد</th>
                <th>تاريخ التعيين</th>
                <th>العمر</th>
                <th>سنوات الخدمة</th>
                <th>تاريخ التقاعد</th>
                <th>الحالة</th>
                <th>المدة المتبقية</th>
                <th>التنبؤ خلال سنة</th>
                <th>التنبيه</th>
                <th>تمديد</th>
                <th>مدة التمديد</th>
                <th>إجراءات</th>
              </tr>
            </thead>
            <tbody>
              {filtered.length === 0 ? (
                <tr><td colSpan="21" className="empty-row">لا توجد بيانات. استورد ملف CSV أو Excel أو استخدم البحث</td></tr>
              ) : (
                filtered.map((emp, idx) => {
                  const calc = calculateRetirement(emp)
                  const rowStyle = calc.status === 'متقاعد'
                    ? { background: '#E8F5E9' }
                    : calc.alertColor !== 'white'
                      ? { background: calc.alertColor }
                      : {}

                  return (
                    <tr
                      key={emp.id || idx}
                      className={getRetirementAlert(emp["تاريخ التقاعد"] || emp.retirementDate || calc.newDate)}
                      style={rowStyle}
                    >
                      <td>
                        <input
                          type="checkbox"
                          aria-label={`تحديد ${calc.name || calc.id}`}
                          checked={selectedRows.includes(emp.id)}
                          onChange={() => toggleSelectedRow(emp.id)}
                        />
                      </td>
                      <td>{calc.recordId}</td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="id" value={editData.id || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '90px'}} />
                        ) : (
                          calc.id || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="name" value={editData.name || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}} />
                        ) : (
                          calc.name || '—'
                        )}
                      </td>
                      <td>{get(emp, ['رقم الموظف', 'employeeNumber']) || '—'}</td>
                      <td>{calc.dept || '—'}</td>
                      <td>{get(emp, ['الشعبة', 'section']) || '—'}</td>
                      <td>{calc.jobTitle || '—'}</td>
                      <td>{calc.phone || '—'}</td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="birthDate" type="date" value={editData.birthDate || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}} />
                        ) : (
                          calc.birthDate || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="hireDate" type="date" value={editData.hireDate || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}} />
                        ) : (
                          calc.hireDate || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="age" value={editData.age || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '60px'}} />
                        ) : (
                          calc.age || 0
                        )}
                      </td>
                      <td>{calc.serviceDuration || '—'}</td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="retirementDate" type="date" value={editData.retirementDate || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}} />
                        ) : (
                          calc.newDate || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="status" value={editData.status || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '90px'}} />
                        ) : (
                          <span className={`status-pill ${calc.status === 'متقاعد' ? 'retired' : 'active'}`}>
                            {calc.status || '—'}
                          </span>
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="remainingText" value={editData.remainingText || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '110px'}} />
                        ) : (
                          calc.remainingText || '—'
                        )}
                      </td>
                      <td>
                        <span className={`binary-prediction ${calc.binaryPrediction === 'نعم' ? 'yes' : calc.binaryPrediction === 'لا' ? 'no' : 'unknown'}`}>
                          {calc.binaryPrediction}
                        </span>
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="alertText" value={editData.alertText || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}} />
                        ) : (
                          <span className={`alert-pill ${calc.alertType || 'none'}`}>
                            {calc.alertText || 'لا يوجد'}
                          </span>
                        )}
                      </td>
                      <td>{get(emp, ['امر اداري', 'تمديد', 'extension']) || 'لا'}</td>
                      <td>{get(emp, ['مدة التمديد', 'extensionDuration']) || '—'}</td>
                      <td>
                        {editingId === emp.id ? (
                          <>
                            <button type="button" onClick={handleSaveEdit} style={{background: '#28a745', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>حفظ</button>
                            <button type="button" onClick={() => { setEditingId(null); setEditData({}) }} style={{background: '#6c757d', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>إلغاء</button>
                          </>
                        ) : (
                          <>
                            <button type="button" onClick={() => handleEditRow(emp)} style={{background: '#ff9800', color: '#111', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>تعديل</button>
                            <button type="button" onClick={() => handleDelete(emp.id)} style={{background: '#f44336', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>حذف</button>
                          </>
                        )}
                      </td>
                    </tr>
                  )
                })
              )}
            </tbody>
          </table>
        </div>

      </div>}

      {page==="employees" && showChart && <div style={{background:'white',padding:20,borderRadius:10}}>
        <h3 style={{textAlign:'center',color:'#002D62',marginTop:0}}>لوحة التحليلات والإحصائيات</h3>
        <div style={{display:'flex',gap:20,flexWrap:'wrap',alignItems:'stretch'}}>
          <div style={{flex:'1 1 420px',minWidth:280,background:'#fff',padding:15,borderRadius:8,boxShadow:'0 0 5px #ddd'}}>
            <h4 style={{textAlign:'center'}}>توزيع الأعمار</h4>
            <ResponsiveContainer width="100%" height={320}>
              <BarChart data={ageData}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="name" />
                <YAxis allowDecimals={false} />
                <Tooltip formatter={(value, name, props) => [`${props.payload.count} موظف`, `${props.payload.percent}%`]} />
                <Legend />
                <Bar dataKey="count" name="عدد الموظفين" fill="#002b5b" />
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div style={{flex:'1 1 420px',minWidth:280,background:'#fff',padding:15,borderRadius:8,boxShadow:'0 0 5px #ddd'}}>
            <h4 style={{textAlign:'center'}}>توزيع الأقسام</h4>
            <ResponsiveContainer width="100%" height={320}>
              <PieChart>
                <Pie data={deptData} dataKey="count" nameKey="name" cx="50%" cy="50%" outerRadius={105} label={({name, percent}) => `${name} ${Number(percent).toFixed(1)}%`}>
                  {deptData.map((entry, index) => <Cell key={`cell-${entry.name}-${index}`} fill={COLORS[index % COLORS.length]} />)}
                </Pie>
                <Tooltip formatter={(value, name, props) => [`${value} موظف`, `${props.payload.percent}%`]} />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>
        {analysisReport && <div style={{marginTop:20,background:'#E1BEE7',padding:15,borderRadius:8}}>
          <h4 style={{textAlign:'center'}}>تقرير التحليل الذكي - العدد الكلي: {analysisReport.total}</h4>
          <div style={{display:'flex',justifyContent:'center',gap:10,marginBottom:15}}>
            <button type="button" onClick={handleExportPDF} style={{background:'#dc3545',color:'#fff',padding:'8px 16px',border:'none',borderRadius:6,cursor:'pointer'}}>تصدير PDF</button>
          </div>
          <div style={{display:'flex',gap:20,flexWrap:'wrap',alignItems:'stretch'}}>
            <div style={{flex:'1 1 420px',minWidth:280,height:320}}><h4 style={{textAlign:'center'}}>ملخص التحليل الذكي</h4><ChartPie data={analysisReport.chartData} options={{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}}}} /></div>
            <div style={{flex:'1 1 420px',minWidth:280,height:320}}><h4 style={{textAlign:'center'}}>نسبة المتقاعدين</h4><ChartPie data={analysisReport.retirementStatusChartData} options={{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}}}} /></div>
          </div>
        </div>}
        <p style={{textAlign:'center',marginTop:20,fontSize:12,color:'#666'}}>{DESIGNER_SIGNATURE}</p>
        <button type="button" onClick={handleBackToTable} style={{background:'#003366',color:'#fff',padding:'8px 16px',borderRadius:6,border:'none',marginTop:15,cursor:'pointer'}}>رجوع للجدول</button>
      </div>}

      <footer title="نظام إدارة المتقاعدين - البصرة" style={{textAlign:'center',marginTop:20,marginBottom:50,color:'#666',fontSize:12}}>
        {DESIGNER_SIGNATURE}
      </footer>

      {/* الشريط المتحرك الثابت */}
      <div style={{position:'fixed',bottom:0,left:0,right:0,background:'#002D62',color:'white',padding:'8px 0',overflow:'hidden',zIndex:999}}>
        <marquee behavior="scroll" direction="right" scrollamount="5">
          نظام إدارة المتقاعدين - تنبيه: الموظفين الذين سيتقاعدون خلال 3 شهور يتم تمييزهم باللون البرتقالي | {DESIGNER_SIGNATURE}
        </marquee>
      </div>
    </div>
  )
}

export default App
  