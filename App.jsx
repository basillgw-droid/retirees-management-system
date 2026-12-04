import { useState, useRef, useEffect } from 'react'
import * as XLSX from 'xlsx'
import { BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, PieChart, Pie, Cell } from 'recharts'
import { Pie as ChartPie } from 'react-chartjs-2'
import { Chart as ChartJS, CategoryScale, LinearScale, BarElement, Title, Tooltip as ChartTooltip, Legend as ChartLegend, ArcElement } from 'chart.js'
ChartJS.register(CategoryScale, LinearScale, BarElement, Title, ChartTooltip, ChartLegend, ArcElement)

const admins = [
  {email: "basillgw@gmail.com", password: "Basil@2026", name: "باسل ناجي - ر. مبرمجين اقدم"},
  {email: "mahmood@gmail.com", password: "Mahmood@2026", name: "هشام"}
]

const STORAGE_KEY = "retirement_employees_basra_final_v15"
const LEGACY_STORAGE_KEY = "retirees_final"
const INITIAL_DATA_KEY = "retirement_employees_basra_initial_import_v1"
const USER_ACCOUNTS_KEY = "retirement_employee_accounts_v1"
const ADMIN_ACCOUNTS_KEY = "retirement_admin_accounts_v1"
const AUDIT_LOG_KEY = "retirement_employee_audit_v1"
const EXTERNAL_TRANSFERS_KEY = "retirement_external_transfers_v1"
const ORGANIZATION_CATALOG_KEY = "retirement_organization_catalog_v1"
const THEME_KEY = "retirement_display_theme_v1"
const PAGE_SIZE = 6
const LOGO_URL = `${import.meta.env.BASE_URL}logo.png`
const DEFAULT_PERMISSIONS = { create: false, edit: false, delete: false }
const DEPARTMENT_CHART_COLORS = ['#0072B2', '#E69F00', '#009E73', '#D55E00', '#CC79A7', '#56B4E9', '#8C564B', '#7B61A8', '#3B7A57', '#B33A3A', '#527DAA', '#A67C00']
const getDepartmentChartColor = index => DEPARTMENT_CHART_COLORS[index]
  || `hsl(${Math.round((23 + (index - DEPARTMENT_CHART_COLORS.length) * 137.508) % 360)} 70% 42%)`
const organizationLabels = {departments:"القسم",sections:"الشعبة",units:"الوحدة"}
const INITIAL_FORM_DATA = {
  name: "",
  id: "",
  employeeNumber: "",
  dept: "",
  section: "",
  unit: "",
  birthDate: "",
  hireDate: "",
  retirementDate: "",
  retirementType: "regular",
  extensionDate: "",
  extensionDuration: "",
  extensionType: "",
  adminOrder: "لا",
  jobTitle: "",
  jobGrade: "",
  administrativePosition: "",
  phone: "",
}
const DESIGNER_SIGNATURE = "Designed by Programmer Basil Naji"
const formatDigitalClock = date => new Intl.DateTimeFormat("en-GB", {
  dateStyle: "full",
  timeStyle: "medium",
}).format(date)

function DigitalClock() {
  const [now,setNow] = useState(() => new Date())

  useEffect(() => {
    const intervalId = window.setInterval(() => setNow(new Date()), 1000)
    return () => window.clearInterval(intervalId)
  }, [])

  return <span className="digital-clock" aria-label="الوقت والتاريخ الحالي">{formatDigitalClock(now)}</span>
}

const popupClockMarkup = `<div class="digital-clock print-digital-clock" aria-label="الوقت الحالي"><span id="print-clock"></span></div>
  <script>
    const updatePrintClock = () => {
      const clock = document.getElementById("print-clock");
      if (clock) clock.textContent = new Intl.DateTimeFormat("en-GB", { dateStyle: "full", timeStyle: "medium" }).format(new Date());
    };
    updatePrintClock();
    setInterval(updatePrintClock, 1000);
  </script>`

const hasMartyrExtension = (adminOrder) => {
  if(!adminOrder) return false
  const text = String(adminOrder).toLowerCase()
  return !["لا", "لا يوجد", "لا يوجد تمديد", "no", "none", "0", "-", "--"].includes(text)
}

const getExtensionType = employee => {
  const extensionType = get(employee, ["نوع التمديد", "extensionType"])
  if (["jan-first", "senior-manager"].includes(extensionType)) return "existing"
  return extensionType || (hasMartyrExtension(get(employee, ["امر اداري", "تمديد", "extension", "adminOrder"])) ? "existing" : "")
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

const getExtensionYears = (duration, adminOrder) => {
  if (!hasMartyrExtension(adminOrder)) return 0
  const normalizedDuration = String(duration || '').replace(/[٠-٩]/g, digit => String('٠١٢٣٤٥٦٧٨٩'.indexOf(digit)))
  const durationMatch = normalizedDuration.match(/\d+(?:[.,]\d+)?/)
  const suppliedYears = durationMatch ? Number(durationMatch[0].replace(',', '.')) : 0
  return suppliedYears > 0 ? suppliedYears : 5
}

const applyExtension = (retirementDate, adminOrder, duration, hasSuppliedDate = false) => {
  const extensionYears = getExtensionYears(duration, adminOrder)
  if (!retirementDate || hasSuppliedDate || extensionYears <= 0) return retirementDate
  const totalMonths = Math.round(extensionYears * 12)
  const targetMonth = retirementDate.getMonth() + totalMonths
  const targetYear = retirementDate.getFullYear() + Math.floor(targetMonth / 12)
  const month = (targetMonth % 12 + 12) % 12
  const day = Math.min(retirementDate.getDate(), new Date(targetYear, month + 1, 0).getDate())
  const extendedDate = new Date(retirementDate)
  extendedDate.setFullYear(targetYear, month, day)
  return extendedDate
}

const formatDate = (d) =>!d? "-" : `${d.getFullYear()}/${String(d.getMonth() + 1).padStart(2, '0')}/${String(d.getDate()).padStart(2, '0')}`
const toInputDate = (value) => {
  const date = parseDate(value)
  return date ? `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}` : ""
}
const getLegalRetirementInputDate = birthDate => toInputDate(predictRetirement(parseDate(birthDate)))
const getTodayInputDate = () => {
  const today = new Date()
  return `${today.getFullYear()}-${String(today.getMonth() + 1).padStart(2, '0')}-${String(today.getDate()).padStart(2, '0')}`
}
const get = (row, names) => { for(let n of names) if(row[n]!== undefined && String(row[n]).trim()) return String(row[n]).trim(); return "" }
const employeeAuditFields = [
  {field:"اسم الموظف", names:["اسم الموظف", "الاسم", "name"]},
  {field:"رقم البصمة", names:["رقم البصمة", "رقم البصيخان", "fingerprint"]},
  {field:"رقم الموظف", names:["رقم الموظف", "employeeNumber"]},
  {field:"القسم", names:["القسم", "department"]},
  {field:"الشعبة", names:["الشعبة", "section"]},
  {field:"الوحدة", names:["الوحدة", "الوحده", "unit"]},
  {field:"العنوان الوظيفي", names:["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "jobTitle"]},
  {field:"الدرجة الوظيفية", names:["الدرجة الوظيفية", "الدرجة", "jobGrade", "grade"]},
  {field:"المنصب الإداري", names:["المنصب الإداري", "الصفة الإدارية", "administrativePosition", "managementPosition"]},
  {field:"الهاتف", names:["رقم الهاتف", "الهاتف", "phone"]},
  {field:"تاريخ الميلاد", names:["تاريخ الميلاد", "تاريخ الولادة", "birthDate"], date:true},
  {field:"تاريخ التعيين", names:["تاريخ التعيين", "hireDate"], date:true},
  {field:"العمر", names:["العمر", "age"]},
  {field:"تاريخ التقاعد", names:["تاريخ التقاعد", "retirementDate"], date:true},
  {field:"نوع التقاعد", names:["نوع التقاعد", "retirementType"]},
  {field:"أمر التمديد", names:["امر اداري", "تمديد", "extension", "adminOrder"]},
  {field:"نوع التمديد", names:["نوع التمديد", "extensionType"]},
  {field:"تاريخ التمديد", names:["تاريخ التمديد", "تاریخ التمدید", "extensionDate"], date:true},
  {field:"مدة التمديد", names:["مدة التمديد", "extensionDuration"]},
  {field:"حالة الموظف", names:["حالة الموظف", "employmentStatus"]},
  {field:"تاريخ تغيير الحالة", names:["تاريخ تغيير الحالة", "employmentStatusDate"], date:true},
  {field:"سبب النقل", names:["سبب النقل", "employmentStatusReason"]},
]
const getEmployeeChangeDetails = (before, after) => employeeAuditFields.flatMap(({field, names, date}) => {
  const formatValue = employee => {
    const value = get(employee, names)
    if (!value) return "—"
    if (date) return formatDate(parseDate(value))
    return value
  }
  const oldValue = formatValue(before)
  const newValue = formatValue(after)
  return oldValue === newValue ? [] : [{field, oldValue, newValue}]
})
const uniqueValues = (values) => [...new Set(values.map(value => String(value || "").trim()).filter(Boolean))]
const normalizeOrganizationEntries = (storedEntries, employees, category) => {
  const nameFields = category === "sections" ? ["الشعبة", "section"] : ["الوحدة", "الوحده", "unit"]
  const entries = (Array.isArray(storedEntries) ? storedEntries : []).flatMap(entry => {
    if (typeof entry === "string") {
      const name = entry.trim()
      return name ? [{name, department:"", section:""}] : []
    }
    if (entry && typeof entry === "object" && typeof entry.name === "string" && entry.name.trim()) {
      return [{
        name:entry.name.trim(),
        department:String(entry.department || "").trim(),
        section:category === "units" ? String(entry.section || "").trim() : "",
      }]
    }
    return []
  })
  const knownNames = new Set(entries.map(entry => entry.name))
  entries.push(...uniqueValues(employees.map(employee => get(employee, nameFields)))
    .filter(name => !knownNames.has(name))
    .map(name => ({name,department:"",section:""})))
  return [...new Map(entries.map(entry => [`${entry.name}\u0000${entry.department}\u0000${entry.section}`, entry])).values()]
}
const isOrganizationUnitAvailable = (entry, department, section) =>
  (!entry.department || entry.department === department)
  && (!entry.section || entry.section === section)
const normalizeDigits = (value) => String(value ?? '').replace(/[٠-٩۰-۹]/g, digit => {
  const digitIndex = '٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹'.indexOf(digit)
  return String(digitIndex < 10 ? digitIndex : digitIndex - 10)
})
const getNumber = (value) => {
  const number = Number(normalizeDigits(value))
  return Number.isFinite(number) ? number : 0
}
const parseEmployeeAge = (value) => {
  const match = normalizeDigits(value).match(/\d+/)
  const age = match ? Number(match[0]) : NaN
  return Number.isInteger(age) && age > 0 ? age : null
}

const hashPassword = async (password, existingSalt) => {
  if (!window.crypto?.subtle) throw new Error("تشفير كلمات المرور غير متاح في هذا المتصفح")
  const saltBytes = existingSalt
    ? Uint8Array.from(atob(existingSalt), character => character.charCodeAt(0))
    : window.crypto.getRandomValues(new Uint8Array(16))
  const key = await window.crypto.subtle.importKey(
    "raw",
    new TextEncoder().encode(password),
    "PBKDF2",
    false,
    ["deriveBits"]
  )
  const bits = await window.crypto.subtle.deriveBits(
    { name: "PBKDF2", salt: saltBytes, iterations: 120000, hash: "SHA-256" },
    key,
    256
  )
  return {
    salt: existingSalt || btoa(String.fromCharCode(...saltBytes)),
    hash: Array.from(new Uint8Array(bits), byte => byte.toString(16).padStart(2, "0")).join(""),
  }
}

const getExtensionEligibilityPrediction = (employee, referenceDate = new Date()) => {
  const birthDate = parseDate(get(employee, ["تاريخ الولادة", "تاريخ الميلاد", "birthDate"]))
  const suppliedRetirementDate = parseDate(get(employee, ["تاريخ التقاعد", "retirementDate"]))
  const retirementDate = suppliedRetirementDate || predictRetirement(birthDate)
  if (!retirementDate) return {eligible: false, daysLeft: null}

  const today = new Date(referenceDate.getFullYear(), referenceDate.getMonth(), referenceDate.getDate())
  const retirementDay = new Date(retirementDate.getFullYear(), retirementDate.getMonth(), retirementDate.getDate())
  const daysLeft = Math.ceil((retirementDay - today) / (1000 * 60 * 60 * 24))
  return {eligible: daysLeft > 0 && daysLeft <= 180, daysLeft}
}

const getEarlyRetirementValidationError = employee => {
  if (get(employee, ["نوع التقاعد", "retirementType"]) !== "employee-request") return ""
  const birthDate = parseDate(get(employee, ["تاريخ الولادة", "تاريخ الميلاد", "birthDate"]))
  const retirementDate = parseDate(get(employee, ["تاريخ التقاعد", "retirementDate"]))
  if (!retirementDate) return "يرجى إدخال تاريخ التقاعد الذي طلبه الموظف"
  if (!birthDate || retirementDate >= predictRetirement(birthDate)) {
    return "يجب أن يكون تاريخ التقاعد بطلب الموظف قبل بلوغه سن التقاعد"
  }
  return ""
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

const getServiceEndDate = (employee, retirementDate, today = new Date()) => {
  const todayDate = new Date(today.getFullYear(), today.getMonth(), today.getDate())
  const storedEndDate = parseDate(get(employee, ["تاريخ تغيير الحالة", "employmentStatusDate"]))
  if (get(employee, ["حالة الموظف", "employmentStatus"]) === "خارج الشركة" && storedEndDate) {
    return storedEndDate
  }
  const retirement = parseDate(retirementDate)
  return retirement && retirement < todayDate ? retirement : todayDate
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
    const unit = get(emp, ["الوحدة", "الوحده", "unit"])
    const birthDate = get(emp, ["تاريخ الولادة", "تاریخ الولادة", "تاريخ الميلاد", "birthDate"])
    const age = get(emp, ["العمر", "Age", "age"])
    const normalizedAge = parseEmployeeAge(age) || 0
    const hireDate = get(emp, ["تاريخ التعيين", "hireDate"])
    const retirementDate = get(emp, ["تاريخ التقاعد", "retirementDate"])
    const serviceYears = get(emp, ["مدة خدمة", "خدمة", "سنوات الخدمة", "serviceYears"])
    const extensionDate = get(emp, ["تاريخ التمديد", "تاریخ التمدید", "تاريخ التمديد امر اداري", "extensionDate"])
    const storedExtensionDuration = get(emp, ["مدة التمديد", "extensionDuration"])
    const storedExtensionType = get(emp, ["نوع التمديد", "extensionType"])
    const extensionType = getExtensionType(emp)
    const isLegacySpecialExtension = ["jan-first", "senior-manager"].includes(storedExtensionType)
    const extensionDuration = isLegacySpecialExtension
      ? storedExtensionDuration || "0.5"
      : storedExtensionDuration
    const storedAdminOrder = get(emp, ["امر اداري", "تمديد", "extension", "صلة القرابة للشهيد", "Relation"]) || "لا"
    const adminOrder = isLegacySpecialExtension ? "نعم" : storedAdminOrder
    const retirementType = get(emp, ["نوع التقاعد", "retirementType"]) || "regular"
    const jobTitle = get(emp, ["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "المسمى الوظيفي", "jobTitle"])
    const jobGrade = get(emp, ["الدرجة الوظيفية", "الدرجة", "jobGrade", "grade"])
    const administrativePosition = get(emp, ["المنصب الإداري", "الصفة الإدارية", "administrativePosition", "managementPosition"])
    const employmentStatus = get(emp, ["حالة الموظف", "employmentStatus"]) || "داخل الشركة"
    const employmentStatusDate = get(emp, ["تاريخ تغيير الحالة", "employmentStatusDate"])
    const employmentStatusReason = get(emp, ["سبب النقل", "employmentStatusReason"])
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
      unit,
      birthDate,
      age: normalizedAge,
      hireDate,
      retirementDate,
      retirementType,
      serviceYears: getNumber(serviceYears),
      extensionDate,
      extensionDuration,
      extensionType,
      adminOrder,
      jobTitle,
      jobGrade,
      administrativePosition,
      employmentStatus,
      employmentStatusDate,
      employmentStatusReason,
      phone,
      "اسم الموظف": name,
      "رقم البصمة": fingerprint,
      "رقم الموظف": employeeNumber,
      "ID": recordId,
      "القسم": department,
      "الشعبة": section,
      "الوحدة": unit,
      "تاريخ الولادة": birthDate,
      "تاريخ الميلاد": birthDate,
      "العمر": normalizedAge,
      "تاريخ التعيين": hireDate,
      "تاريخ التقاعد": retirementDate,
      "نوع التقاعد": retirementType,
      "مدة خدمة": getNumber(serviceYears),
      "سنوات الخدمة": getNumber(serviceYears),
      "تاريخ التمديد": extensionDate,
      "مدة التمديد": extensionDuration,
      "نوع التمديد": extensionType,
      "العنوان الوظيفي": jobTitle,
      "الدرجة الوظيفية": jobGrade,
      "المنصب الإداري": administrativePosition,
      "حالة الموظف": employmentStatus,
      "تاريخ تغيير الحالة": employmentStatusDate,
      "سبب النقل": employmentStatusReason,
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
  const employmentStatus=get(emp,["حالة الموظف", "employmentStatus"]) || "داخل الشركة"
  const extensionDate=get(emp,["تاريخ التمديد", "تاریخ التمدید", "تاريخ التمديد امر اداري", "extensionDate"])
  const jobTitle=get(emp,["العنوان الوظيفي","الوظيفة","Title"])
  const phone=get(emp,["رقم الهاتف","الهاتف"])
  const birth=parseDate(birthStr)
  const suppliedRetirementDate = parseDate(get(emp, ["تاريخ التقاعد", "تاریخ التقاعد", "retirementDate"]))
  const extensionEligibility = getExtensionEligibilityPrediction(emp)
  const today=new Date()

  if(!birth) {
    const extensionYears = getExtensionYears(extensionDuration, adminOrder)
    const final = suppliedRetirementDate ? applyExtension(suppliedRetirementDate, adminOrder, extensionDuration) : null
    const serviceEndDate = getServiceEndDate(emp, final, today)
    const todayDate = new Date(today.getFullYear(), today.getMonth(), today.getDate())
    const retirementDay = final ? new Date(final.getFullYear(), final.getMonth(), final.getDate()) : null
    const remainingServiceDuration = retirementDay && retirementDay > todayDate
      ? getServiceDuration(todayDate, retirementDay)
      : retirementDay ? "0 يوم، 0 شهر، 0 سنة" : "-"
    const projectedServiceEndDate = final || serviceEndDate
    const daysLeft = final ? Math.ceil((final - today) / (1000 * 60 * 60 * 24)) : 9999
    const hasExtension = extensionYears > 0 || Boolean(parseDate(extensionDate)) || Boolean(extensionDuration && !["لا", "لا يوجد", "0", "-", "--"].includes(extensionDuration.toLowerCase()))
    return {
      recordId,name,id,dept,jobTitle,phone,
      age:emp.ageManuallyEdited ? getNumber(get(emp, ["العمر", "age"])) : parseEmployeeAge(get(emp, ["العمر", "Age", "age"])) || 0,
      ageGroup:"-",newDate:formatDate(final),originalDate:"-",
      status:employmentStatus === "خارج الشركة" ? "خارج الشركة" : final ? (final <= today ? "متقاعد" : "بالخدمة") : "-",
      daysLeft,remainingText:final ? formatRemainingTime(daysLeft) : "-",
      binaryPrediction:final && daysLeft > 0 && daysLeft <= 365 ? "نعم" : "لا",
      alertColor:"white",alertType:"",alertText:"",birthDate:"-",birthRaw:birthStr,
      hireDate:formatDate(parseDate(hireStr)),
      serviceDuration:getServiceDuration(hireStr, serviceEndDate),
      remainingServiceDuration,
      projectedServiceDuration:getServiceDuration(hireStr, projectedServiceEndDate),
      adminOrder,extensionDuration,extensionYears,hasExtension,extensionEligibility,
    }
  }

  let calculatedAge=today.getFullYear()-birth.getFullYear()
  if(today.getMonth()<birth.getMonth() || (today.getMonth()===birth.getMonth() && today.getDate()<birth.getDate())) calculatedAge--
  const age=emp.ageManuallyEdited ? getNumber(get(emp, ["العمر", "age"])) : calculatedAge
  let ageGroup=age<50?"أقل من 50":age<=55?"50-55":age<=60?"55-60":"60+"

  const original = predictRetirement(birth)

  const extensionYears = getExtensionYears(extensionDuration, adminOrder)
  const retirementBaseDate = suppliedRetirementDate || original
  const final = applyExtension(retirementBaseDate, adminOrder, extensionDuration)
  const serviceEndDate = getServiceEndDate(emp, final, today)
  const todayDate = new Date(today.getFullYear(), today.getMonth(), today.getDate())
  const retirementDay = new Date(final.getFullYear(), final.getMonth(), final.getDate())
  const remainingServiceDuration = retirementDay > todayDate
    ? getServiceDuration(todayDate, retirementDay)
    : "0 يوم، 0 شهر، 0 سنة"
  const projectedServiceEndDate = final

  const status=employmentStatus === "خارج الشركة" ? "خارج الشركة" : final<=today?"متقاعد":"بالخدمة"
  const daysLeft=Math.ceil((final-today)/(1000*60*60*24))
  const remainingText = formatRemainingTime(daysLeft)
  const binaryPrediction = daysLeft > 0 && daysLeft <= 365 ? "نعم" : "لا"

  let alertColor="white", alertType="", alertText=""
  if(daysLeft<=30&&daysLeft>0){alertColor="#FFCDD2"; alertType="red"; alertText="حرج - اقل من شهر"}
  else if(daysLeft<=90&&daysLeft>0){alertColor="#FFECB3"; alertType="orange"; alertText="تنبيه - اقل من 3 شهور"}
  else if(daysLeft<=365&&daysLeft>0){alertColor="#FFF9C4"; alertType="yellow"; alertText="قريب - اقل من سنة"}

  const hasExtension = extensionYears > 0 || Boolean(parseDate(extensionDate)) || Boolean(extensionDuration && !["لا", "لا يوجد", "0", "-", "--"].includes(extensionDuration.toLowerCase()))
  return {recordId,name,id,dept,jobTitle,phone,age,ageGroup,newDate:formatDate(final),originalDate:formatDate(original),status,daysLeft,remainingText,binaryPrediction,alertColor,alertType,alertText,birthDate:formatDate(birth),birthRaw:birthStr,hireDate:formatDate(parseDate(hireStr)),serviceDuration:getServiceDuration(hireStr, serviceEndDate),remainingServiceDuration,projectedServiceDuration:getServiceDuration(hireStr, projectedServiceEndDate),adminOrder,extensionDuration,extensionYears,hasExtension,extensionEligibility}
}

function App() {
  const [theme,setTheme]=useState(() => {
    try {
      return localStorage.getItem(THEME_KEY) === "dark" ? "dark" : "light"
    } catch {
      return "light"
    }
  })
  const [loggedIn,setLoggedIn]=useState(false)
  const [page,setPage]=useState("login")
  const [showChart,setShowChart]=useState(false)
  const [analyticsDepartment,setAnalyticsDepartment]=useState("")
  const [currentUser,setCurrentUser]=useState(null)
  const [adminAccounts,setAdminAccounts]=useState(() => {
    try {
      const stored = localStorage.getItem(ADMIN_ACCOUNTS_KEY)
      const parsed = stored ? JSON.parse(stored) : null
      return Array.isArray(parsed)
        ? parsed
        : admins.map(account => ({...account,id:`admin-${account.email.toLowerCase()}`}))
    } catch {
      return admins.map(account => ({...account,id:`admin-${account.email.toLowerCase()}`}))
    }
  })
  const [users,setUsers]=useState(() => {
    try {
      const stored = JSON.parse(localStorage.getItem(USER_ACCOUNTS_KEY) || "[]")
      return Array.isArray(stored) ? stored : []
    } catch {
      return []
    }
  })
  const [auditLog,setAuditLog]=useState(() => {
    try {
      const stored = JSON.parse(localStorage.getItem(AUDIT_LOG_KEY) || "[]")
      return Array.isArray(stored) ? stored : []
    } catch {
      return []
    }
  })
  const [externalTransfers,setExternalTransfers]=useState(() => {
    try {
      const stored = JSON.parse(localStorage.getItem(EXTERNAL_TRANSFERS_KEY) || "[]")
      return Array.isArray(stored) ? stored : []
    } catch {
      return []
    }
  })
  const [employees,setEmployees]=useState(() => {
    return loadStoredEmployees()
  })
  const [organizationCatalog,setOrganizationCatalog]=useState(() => {
    let stored = {}
    try {
      stored = JSON.parse(localStorage.getItem(ORGANIZATION_CATALOG_KEY) || "{}")
    } catch {
      stored = {}
    }
    if (!stored || typeof stored !== "object") stored = {}
    const currentEmployees = loadStoredEmployees()
    return {
      departments: uniqueValues([...(Array.isArray(stored.departments) ? stored.departments : []), ...currentEmployees.map(employee => get(employee, ["القسم", "department"]))]),
      sections: normalizeOrganizationEntries(stored.sections, currentEmployees, "sections"),
      units: normalizeOrganizationEntries(stored.units, currentEmployees, "units"),
    }
  })
  const [organizationInputs,setOrganizationInputs]=useState({departments:"",sections:"",units:"",sectionsDepartment:"",unitsDepartment:"",unitsSection:""})
  const [tableKey,setTableKey]=useState(0)
  const [currentPage,setCurrentPage]=useState(0)
  const [searchTerm,setSearchTerm]=useState("")
  const [deptFilter,setDeptFilter]=useState("")
  const [sectionFilter,setSectionFilter]=useState("")
  const [unitFilter,setUnitFilter]=useState("")
  const [showRetiredOnly,setShowRetiredOnly]=useState(false)
  const [showUnder30Only,setShowUnder30Only]=useState(false)
  const [retiredSearchTerm,setRetiredSearchTerm]=useState("")
  const [email,setEmail]=useState("")
  const [password,setPassword]=useState("")
  const [showForm,setShowForm]=useState(false)
  const [showTransferModal,setShowTransferModal]=useState(false)
  const [transferData,setTransferData]=useState({employeeId:"",employmentStatus:"داخل الشركة",department:"",section:"",unit:"",date:toInputDate(new Date()),destinationCompany:"",reason:""})
  const [editIndex,setEditIndex]=useState(null)
  const [editingId,setEditingId]=useState(null)
  const [editData,setEditData]=useState({})
  const [analysisReport,setAnalysisReport]=useState(null)
  const [selectedRows,setSelectedRows]=useState([])
  const [deletedBackup,setDeletedBackup]=useState(null)
  const [showUndo,setShowUndo]=useState(false)
  const [importMsg,setImportMsg]=useState("")
  const [showAddModal,setShowAddModal]=useState(false)
  const [showPasswordChange,setShowPasswordChange]=useState(false)
  const [passwordChange,setPasswordChange]=useState({password:"",confirmation:""})
  const [newUser,setNewUser]=useState({name:"",username:"",password:"",passwordConfirmation:"",permissions:{...DEFAULT_PERMISSIONS}})
  const [showNewUserPassword,setShowNewUserPassword]=useState(false)
  const [newAdmin,setNewAdmin]=useState({name:"",email:"",password:"",passwordConfirmation:""})
  const [showNewAdminPassword,setShowNewAdminPassword]=useState(false)
  const [storageReady,setStorageReady]=useState(() => (
    loadStoredEmployees().length > 0 || localStorage.getItem(INITIAL_DATA_KEY) === "complete"
  ))
  const [formData,setFormData]=useState(INITIAL_FORM_DATA)
  const fileInputRef=useRef(null)
  const undoTimerRef = useRef(null)

  useEffect(() => {
    document.title = "نظام إدارة المتقاعدين"
  }, [])

  useEffect(() => {
    if (storageReady) return
    let cancelled = false

    const loadInitialData = async () => {
      try {
        const response = await fetch(`${import.meta.env.BASE_URL}exports.csv.xlsx`)
        if (response.status === 404) return
        if (!response.ok) throw new Error(`HTTP ${response.status}`)

        const workbook = XLSX.read(await response.arrayBuffer(), {type: "array"})
        const worksheet = workbook.Sheets[workbook.SheetNames[0]]
        const rows = XLSX.utils.sheet_to_json(worksheet, {defval: "", raw: false})
          .filter(row => get(row, ["اسم الموظف", "الاسم", "name"]))
        const loadedEmployees = cleanAndFillData(rows)
        if (!loadedEmployees.length) throw new Error("The packaged employee data file contains no records.")
        if (cancelled || loadStoredEmployees().length) return

        setEmployees(loadedEmployees)
        setOrganizationCatalog(previous => ({
          departments: uniqueValues([...previous.departments, ...loadedEmployees.map(employee => get(employee, ["القسم", "department"]))]),
          sections: normalizeOrganizationEntries(previous.sections, loadedEmployees, "sections"),
          units: normalizeOrganizationEntries(previous.units, loadedEmployees, "units"),
        }))
        localStorage.setItem(INITIAL_DATA_KEY, "complete")
        setImportMsg(`تم تحميل ${loadedEmployees.length} موظف من ملف البيانات المرفق`)
      } catch (error) {
        if (!cancelled) console.error("تعذر تحميل ملف بيانات المتقاعدين المرفق:", error)
      } finally {
        if (!cancelled) setStorageReady(true)
      }
    }

    loadInitialData()
    return () => {
      cancelled = true
    }
  }, [storageReady])

  useEffect(() => {
    localStorage.setItem(THEME_KEY, theme)
  }, [theme])

  // فلترة الجدول
  const filtered = (() => {
  let d = employees

  if (showRetiredOnly) {
    d = d.filter(e => calculateRetirement(e).status === "متقاعد")
  }
  if (showUnder30Only) {
    d = d.filter(e => {
      const age = calculateRetirement(e).age
      return age > 0 && age < 30
    })
  }
  if (searchTerm) {
    const normalizeSearch = value => String(value || '')
      .replace(/[٠-٩]/g, digit => String('٠١٢٣٤٥٦٧٨٩'.indexOf(digit)))
      .trim()
      .toLowerCase()
    const query = normalizeSearch(searchTerm)
    const exactFingerprintMatches = /^\d+$/.test(query)
      ? d.filter(employee => normalizeSearch(get(employee, ["رقم البصمة", "رقم البصيخان", "fingerprint"])) === query)
      : []

    d = exactFingerprintMatches.length ? exactFingerprintMatches : d.filter(e => {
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
  if (sectionFilter) {
    d = d.filter(e => get(e, ["الشعبة", "section"]) === sectionFilter)
  }
  if (unitFilter) {
    d = d.filter(e => get(e, ["الوحدة", "الوحده", "unit"]) === unitFilter)
  }

  return d
})()

const retiredEmployees = employees.filter(employee => {
  const retirement = calculateRetirement(employee)
  return retirement.status === "متقاعد" && retirement.age >= 60
})
const under30Employees = employees.filter(employee => {
  const age = calculateRetirement(employee).age
  return age > 0 && age < 30
})
const filteredRetiredEmployees = retiredEmployees.filter(employee => {
  const query = retiredSearchTerm.trim().toLowerCase()
  if (!query) return true
  const retirement = calculateRetirement(employee)
  return [
    retirement.recordId,
    retirement.name,
    retirement.id,
    retirement.dept,
    retirement.jobTitle,
    get(employee, ["رقم الموظف", "employeeNumber"]),
  ].some(value => String(value || "").toLowerCase().includes(query))
})
const retiredAuditEntries = auditLog.filter(entry => filteredRetiredEmployees.some(employee => {
  const retirement = calculateRetirement(employee)
  const identifiers = [employee.id, employee.recordId, retirement.recordId].filter(Boolean).map(String)
  return (entry.employeeId && identifiers.includes(String(entry.employeeId)))
    || identifiers.includes(String(entry.recordId || ""))
}))
const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE))
const displayPage = Math.min(currentPage, totalPages - 1)
const pageEmployees = filtered.slice(displayPage * PAGE_SIZE, (displayPage + 1) * PAGE_SIZE)
const firstVisibleRecord = filtered.length ? displayPage * PAGE_SIZE + 1 : 0
const lastVisibleRecord = Math.min((displayPage + 1) * PAGE_SIZE, filtered.length)

useEffect(() => {
  if (currentPage >= totalPages) setCurrentPage(totalPages - 1)
}, [currentPage, totalPages])

// 2. الحفظ بالـ localStorage
useEffect(() => {
  if (storageReady) {
    const serialized = JSON.stringify(employees)
    localStorage.setItem(STORAGE_KEY, serialized)
    localStorage.setItem(LEGACY_STORAGE_KEY, serialized)
  }
}, [employees, storageReady])

useEffect(() => {
  localStorage.setItem(USER_ACCOUNTS_KEY, JSON.stringify(users))
}, [users])

useEffect(() => {
  localStorage.setItem(ADMIN_ACCOUNTS_KEY, JSON.stringify(adminAccounts))
}, [adminAccounts])

useEffect(() => {
  localStorage.setItem(AUDIT_LOG_KEY, JSON.stringify(auditLog))
}, [auditLog])

useEffect(() => {
  localStorage.setItem(EXTERNAL_TRANSFERS_KEY, JSON.stringify(externalTransfers))
}, [externalTransfers])

useEffect(() => {
  localStorage.setItem(ORGANIZATION_CATALOG_KEY, JSON.stringify(organizationCatalog))
}, [organizationCatalog])

const appendAuditLog = (entries) => {
  const timestamp = new Date().toISOString()
  setAuditLog(previous => [
    ...entries.map(entry => ({...entry, actor: currentUser?.name || "غير معروف", timestamp})),
    ...previous,
  ])
}

const hasPermission = (permission) => currentUser?.isAdmin || Boolean(currentUser?.permissions?.[permission])

const addOrganizationValue = (category) => {
  if (!currentUser?.isAdmin) return alert("إدارة الهيكل التنظيمي متاحة للأدمن فقط")
  const value = organizationInputs[category].trim()
  if (!value) return alert("يرجى إدخال اسم القسم أو الشعبة أو الوحدة")
  const department = category === "sections" || category === "units"
    ? organizationInputs[`${category}Department`]
    : ""
  const section = category === "units" ? organizationInputs.unitsSection : ""
  const alreadyExists = organizationCatalog[category].some(existing => category === "departments"
    ? existing.localeCompare(value, "ar", {sensitivity:"base"}) === 0
    : existing.name.localeCompare(value, "ar", {sensitivity:"base"}) === 0
      && existing.department === department
      && (category !== "units" || existing.section === section))
  if (alreadyExists) {
    return alert("هذا الاسم موجود مسبقًا")
  }
  const addedValue = category === "departments" ? value : {name:value,department,...(category === "units" ? {section} : {})}
  setOrganizationCatalog(previous => ({
    ...previous,
    [category]:category === "departments"
      ? uniqueValues([...previous[category], addedValue])
      : [...previous[category], addedValue],
  }))
  setOrganizationInputs(previous => ({...previous, [category]:"",...(category === "units" ? {unitsSection:""} : {})}))
  const parentDetails = [department, section ? `شعبة ${section}` : ""].filter(Boolean).join(" - ")
  appendAuditLog([{action:`استحداث ${organizationLabels[category]}`,recordId:"—",recordName:parentDetails ? `${value} - ${parentDetails}` : value}])
}

const deleteOrganizationValue = (category, entry) => {
  if (!currentUser?.isAdmin) return alert("إدارة الهيكل التنظيمي متاحة للأدمن فقط")
  const name = category === "departments" ? entry : entry.name
  const department = category === "departments" ? "" : entry.department
  const employeeField = category === "departments"
    ? ["القسم", "department"]
    : category === "sections"
      ? ["الشعبة", "section"]
      : ["الوحدة", "الوحده", "unit"]
  const affectedEmployees = employees.filter(employee =>
    get(employee, employeeField) === name
    && (category === "departments" || !department || get(employee, ["القسم", "department"]) === department)
    && (category !== "units" || !entry.section || get(employee, ["الشعبة", "section"]) === entry.section)
  ).length
  const affectedChildren = category === "departments"
    ? organizationCatalog.sections.filter(child => child.department === name).length
      + organizationCatalog.units.filter(child => child.department === name).length
    : category === "sections"
      ? organizationCatalog.units.filter(child => child.section === name && (!department || !child.department || child.department === department)).length
      : 0
  const affectedDetail = category === "departments"
    ? ` سيتم فك ارتباط ${affectedChildren} من الشُعب والوحدات التابعة، وتحديث سجلات ${affectedEmployees} موظفًا إلى «غير محدد».`
    : category === "sections"
      ? ` سيتم فك ارتباط ${affectedChildren} من الوحدات التابعة، وإزالة الشعبة من سجلات ${affectedEmployees} موظفًا.`
    : ` سيتم إزالة القيمة من سجلات ${affectedEmployees} موظفًا مع الاحتفاظ ببقية بياناتهم.`
  if (!window.confirm(`هل تريد حذف ${organizationLabels[category]} «${name}»؟${affectedDetail}`)) return

  setOrganizationCatalog(previous => ({
    ...previous,
    [category]: category === "departments"
      ? previous.departments.filter(existing => existing !== name)
      : previous[category].filter(existing =>
        existing.name !== name
        || existing.department !== department
        || (category === "units" && existing.section !== entry.section)
      ),
    ...(category === "departments" ? {
      sections: previous.sections.map(child => child.department === name ? {...child, department:""} : child),
      units: previous.units.map(child => child.department === name ? {...child, department:""} : child),
    } : category === "sections" ? {
      units: previous.units.map(child =>
        child.section === name && (!department || !child.department || child.department === department)
          ? {...child, section:""}
          : child
      ),
    } : {}),
  }))
  if (affectedEmployees) {
    setEmployees(previous => previous.map(employee => {
      const matchesEntry = get(employee, employeeField) === name
        && (category === "departments" || !department || get(employee, ["القسم", "department"]) === department)
        && (category !== "units" || !entry.section || get(employee, ["الشعبة", "section"]) === entry.section)
      if (!matchesEntry) return employee
      if (category === "departments") return {...employee, "القسم":"غير محدد", department:"غير محدد"}
      if (category === "sections") return {...employee, "الشعبة":"", section:""}
      return {...employee, "الوحدة":"", "الوحده":"", unit:""}
    }))
  }
  appendAuditLog([{
    action:`حذف ${organizationLabels[category]}`,
    recordId:"—",
    recordName:department ? `${name} - ${department}` : name,
  }])
}

const updateOrganizationDepartment = (category, entry, department) => {
  const section = category === "units" && entry.section && !organizationCatalog.sections.some(candidate =>
    candidate.name === entry.section && (!candidate.department || candidate.department === department)
  ) ? "" : entry.section
  const duplicate = organizationCatalog[category].some(existing =>
    existing !== entry
    && existing.name === entry.name
    && existing.department === department
    && (category !== "units" || existing.section === section)
  )
  if (duplicate) return alert("يوجد اسم مطابق مرتبط بالقسم المحدد مسبقًا")
  setOrganizationCatalog(previous => ({
    ...previous,
    [category]:previous[category].map(existing =>
      existing.name === entry.name && existing.department === entry.department
        ? {...existing,department,...(category === "units" ? {section} : {})}
        : existing
    ),
  }))
  appendAuditLog([{
    action:`تعديل تبعية ${organizationLabels[category]}`,
    recordId:"—",
    recordName:`${entry.name}: ${entry.department || "مستقلة"} ← ${department || "مستقلة"}`,
  }])
}

const updateOrganizationSection = (entry, section) => {
  const matchingSection = organizationCatalog.sections.find(candidate =>
    candidate.name === section && (!entry.department || !candidate.department || candidate.department === entry.department)
  )
  const department = matchingSection?.department || entry.department
  const duplicate = organizationCatalog.units.some(existing =>
    existing !== entry
    && existing.name === entry.name
    && existing.department === department
    && existing.section === section
  )
  if (duplicate) return alert("يوجد اسم وحدة مطابق مرتبط بالقسم والشعبة المحددين مسبقًا")
  setOrganizationCatalog(previous => ({
    ...previous,
    units:previous.units.map(existing =>
      existing.name === entry.name
        && existing.department === entry.department
        && existing.section === entry.section
        ? {...existing,department,section}
        : existing
    ),
  }))
  appendAuditLog([{
    action:"تعديل تبعية الوحدة للشعبة",
    recordId:"—",
    recordName:`${entry.name}: ${entry.section || "مستقلة"} ← ${section || "مستقلة"}`,
  }])
}

// التحليل الذكي
const runSmartAnalysis = async () => {
    const cleaned = cleanAndFillData(employees)
    setEmployees(cleaned)
    const retiringSoonList = cleaned.filter(e=>{const c=calculateRetirement(e); return c.daysLeft<=180 && c.daysLeft>0})
    const extensionEligibleList = cleaned.filter(e=>getExtensionEligibilityPrediction(e).eligible)
    const withExtensionList = cleaned.filter(e=>calculateRetirement(e).hasExtension)
    const retiredWithExtensionList = withExtensionList.filter(e=>calculateRetirement(e).status==="متقاعد")
    const activeList = cleaned.filter(e=>calculateRetirement(e).status==="بالخدمة")
    const total = cleaned.length
    const denominator = total || 1
    const chartData = { labels: [`سيتقاعد خلال 6 شهور ${((retiringSoonList.length/denominator)*100).toFixed(1)}%`, `لديهم تمديد ${((withExtensionList.length/denominator)*100).toFixed(1)}%`, `متقاعدون لديهم تمديد ${((retiredWithExtensionList.length/denominator)*100).toFixed(1)}%`, `بالخدمة ${((activeList.length/denominator)*100).toFixed(1)}%`], datasets: [{ data: [retiringSoonList.length, withExtensionList.length, retiredWithExtensionList.length, activeList.length], backgroundColor: ['#FFA726', '#9C27B0', '#f44336', '#4CAF50'] }] }
    const extensionEligibilityChartData = {
      labels: [
        `مؤهلون للتمديد ${((extensionEligibleList.length/denominator)*100).toFixed(1)}%`,
        `غير مؤهلين حاليًا ${(((total-extensionEligibleList.length)/denominator)*100).toFixed(1)}%`,
      ],
      datasets: [{
        data: [extensionEligibleList.length, total-extensionEligibleList.length],
        backgroundColor: ['#1976D2', '#BDBDBD'],
      }],
    }
    const retirementStatusChartData = {
      labels: [`لديهم تمديد ${((withExtensionList.length/denominator)*100).toFixed(1)}%`, `بلا تمديد ${(((total-withExtensionList.length)/denominator)*100).toFixed(1)}%`],
      datasets: [{
        data: [withExtensionList.length, total-withExtensionList.length],
        backgroundColor: ['#f44336', '#4CAF50'],
      }],
    }
    setAnalysisReport({total, retiringSoon: retiringSoonList.length, extensionEligible: extensionEligibleList.length, withExtension: withExtensionList.length, retiringSoonList, extensionEligibleList, withExtensionList, chartData, extensionEligibilityChartData, retirementStatusChartData})
    setShowChart(true)
}

  const handleBackToTable = () => {
    setShowChart(false)
    setAnalysisReport(null)
  }

  const handleLogin = async (event) => {
    event.preventDefault()
    const username = email.trim()
    try {
      const admin = adminAccounts.find(account => account.email.toLowerCase() === username.toLowerCase())
      if (admin) {
        let validPassword = admin.password === password
        if (admin.passwordHash && admin.salt) {
          const {hash} = await hashPassword(password, admin.salt)
          validPassword = hash === admin.passwordHash
        }
        if (validPassword) {
          setCurrentUser({id: admin.id || `admin-${admin.email.toLowerCase()}`, name: admin.name, isAdmin: true, permissions: {create: true, edit: true, delete: true}})
          setLoggedIn(true)
          setPage("employees")
          return
        }
      }

      const account = users.find(user => user.username?.toLowerCase() === username.toLowerCase())
      if (!account?.passwordHash || !account.salt) {
        alert("اسم المستخدم أو كلمة المرور غير صحيح")
        return
      }
      const {hash} = await hashPassword(password, account.salt)
      if (hash !== account.passwordHash) {
        alert("اسم المستخدم أو كلمة المرور غير صحيح")
        return
      }
      setCurrentUser({id: account.id, name: account.name, isAdmin: false, permissions: account.permissions || DEFAULT_PERMISSIONS, mustChangePassword: Boolean(account.mustChangePassword)})
      setLoggedIn(true)
      setPage("employees")
      if (account.mustChangePassword) setShowPasswordChange(true)
    } catch (error) {
      alert(error.message || "تعذر التحقق من بيانات الدخول")
    }
  }

  const handleLogout = () => {
    setLoggedIn(false)
    setCurrentUser(null)
    setPage("login")
    setEmail("")
    setPassword("")
    setShowPasswordChange(false)
  }

  const handleAddUser = async () => {
    if (!currentUser?.isAdmin) return alert("إضافة المستخدمين متاحة للأدمن فقط")
    const name = newUser.name.trim()
    const username = newUser.username.trim()
    const temporaryPassword = newUser.password
    if (!name || !username || !temporaryPassword || !newUser.passwordConfirmation) return alert("أدخل الاسم واسم الدخول وكلمة المرور وتأكيدها")
    if (username.length < 3) return alert("يجب ألا يقل اسم الدخول عن 3 أحرف")
    if (temporaryPassword.length < 8) return alert("يجب ألا تقل كلمة المرور المؤقتة عن 8 أحرف")
    if (temporaryPassword !== newUser.passwordConfirmation) return alert("كلمة المرور وتأكيدها غير متطابقين")
    if (users.some(user => user.username?.toLowerCase() === username.toLowerCase())) return alert("اسم الدخول مستخدم مسبقًا")
    try {
      const {salt, hash} = await hashPassword(temporaryPassword)
      const account = {
        id: `user-${Date.now()}-${Math.random().toString(36).slice(2)}`,
        name,
        username,
        salt,
        passwordHash: hash,
        mustChangePassword: true,
        permissions: {...newUser.permissions},
      }
      setUsers(previous => [...previous, account])
      setNewUser({name:"",username:"",password:"",passwordConfirmation:"",permissions:{...DEFAULT_PERMISSIONS}})
      setShowNewUserPassword(false)
      setShowAddModal(false)
      alert(`تم إنشاء الحساب. سلّم المستخدم كلمة المرور المؤقتة: ${temporaryPassword}`)
    } catch (error) {
      alert(error.message || "تعذر إنشاء الحساب")
    }
  }

  const handleAddAdmin = async () => {
    if (!currentUser?.isAdmin) return alert("إضافة الأدمن متاحة للأدمن فقط")
    const name = newAdmin.name.trim()
    const adminEmail = newAdmin.email.trim()
    const newPassword = newAdmin.password
    if (!name || !adminEmail || !newPassword || !newAdmin.passwordConfirmation) return alert("أدخل الاسم والبريد الإلكتروني وكلمة المرور وتأكيدها")
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(adminEmail)) return alert("أدخل بريدًا إلكترونيًا صحيحًا")
    if (newPassword.length < 8) return alert("يجب ألا تقل كلمة المرور عن 8 أحرف")
    if (newPassword !== newAdmin.passwordConfirmation) return alert("كلمة المرور وتأكيدها غير متطابقين")
    if (adminAccounts.some(account => account.email.toLowerCase() === adminEmail.toLowerCase())) return alert("البريد الإلكتروني مستخدم لحساب أدمن مسبقًا")
    if (users.some(user => user.username?.toLowerCase() === adminEmail.toLowerCase())) return alert("البريد الإلكتروني مستخدم لحساب آخر مسبقًا")
    try {
      const {salt, hash} = await hashPassword(newPassword)
      const account = {
        id:`admin-${Date.now()}-${Math.random().toString(36).slice(2)}`,
        name,
        email:adminEmail,
        salt,
        passwordHash:hash,
      }
      setAdminAccounts(previous => [...previous, account])
      setAuditLog(previous => [{
        action:"إضافة حساب أدمن",
        recordId:adminEmail,
        recordName:name,
        actor:currentUser.name,
        timestamp:new Date().toISOString(),
      }, ...previous])
      setNewAdmin({name:"",email:"",password:"",passwordConfirmation:""})
      setShowNewAdminPassword(false)
      alert("تم إنشاء حساب الأدمن.")
    } catch (error) {
      alert(error.message || "تعذر إنشاء حساب الأدمن")
    }
  }

  const handleDeleteAdmin = (adminId) => {
    if (!currentUser?.isAdmin) return alert("حذف الأدمن متاح للأدمن فقط")
    const accountToDelete = adminAccounts.find(account => (account.id || `admin-${account.email.toLowerCase()}`) === adminId)
    if (!accountToDelete) return alert("لم يتم العثور على حساب الأدمن")
    if (adminId === currentUser.id) return alert("لا يمكن حذف حساب الأدمن المستخدم حاليًا")
    if (adminAccounts.length <= 1) return alert("لا يمكن حذف آخر حساب أدمن")
    if (!window.confirm(`هل تريد حذف حساب الأدمن "${accountToDelete.name}"؟`)) return
    setAdminAccounts(previous => previous.filter(account => (account.id || `admin-${account.email.toLowerCase()}`) !== adminId))
    setAuditLog(previous => [{
      action:"حذف حساب أدمن",
      recordId:accountToDelete.email,
      recordName:accountToDelete.name,
      actor:currentUser.name,
      timestamp:new Date().toISOString(),
    }, ...previous])
  }

  const handleUserPermissionChange = (userId, permission, enabled) => {
    if (!currentUser?.isAdmin) return
    setUsers(previous => previous.map(user => user.id === userId
      ? {...user, permissions: {...(user.permissions || DEFAULT_PERMISSIONS), [permission]: enabled}}
      : user))
  }

  const handleDeleteUser = (userId) => {
    if (!currentUser?.isAdmin) return alert("حذف المستخدمين متاح للأدمن فقط")
    const accountToDelete = users.find(user => user.id === userId)
    if (!accountToDelete) return alert("لم يتم العثور على حساب المستخدم")
    if (userId === currentUser.id) return alert("لا يمكن حذف الحساب المستخدم حاليًا")
    if (!window.confirm(`هل تريد حذف حساب المستخدم "${accountToDelete.name}"؟`)) return
    setUsers(previous => previous.filter(user => user.id !== userId))
    setAuditLog(previous => [{
      action:"حذف حساب مستخدم",
      recordId:accountToDelete.username,
      recordName:accountToDelete.name,
      actor:currentUser.name,
      timestamp:new Date().toISOString(),
    }, ...previous])
  }

  const handleChangePassword = async (event) => {
    event.preventDefault()
    if (passwordChange.password.length < 8) return alert("يجب ألا تقل كلمة المرور عن 8 أحرف")
    if (passwordChange.password !== passwordChange.confirmation) return alert("كلمتا المرور غير متطابقتين")
    const account = users.find(user => user.id === currentUser?.id)
    if (!account) return alert("لم يتم العثور على حساب المستخدم")
    try {
      const {salt, hash} = await hashPassword(passwordChange.password)
      setUsers(previous => previous.map(user => user.id === account.id
        ? {...user, salt, passwordHash: hash, mustChangePassword: false}
        : user))
      setCurrentUser(previous => ({...previous, mustChangePassword: false}))
      setPasswordChange({password:"",confirmation:""})
      setShowPasswordChange(false)
      alert("تم تغيير كلمة المرور بنجاح")
    } catch (error) {
      alert(error.message || "تعذر تغيير كلمة المرور")
    }
  }
  const handleSave=()=>{
    if (editIndex !== null ? !hasPermission("edit") : !hasPermission("create")) return alert("ليست لديك صلاحية لتنفيذ هذا الإجراء")
    if(!formData.name ||!formData.id ||!formData.birthDate){ alert("الرجاء ملء الاسم ورقم البصمة وتاريخ الميلاد"); return }
    const previousEmployee = editIndex !== null ? employees[editIndex] : null
    const retirementType = formData.retirementType || "regular"
    const revertingToLegalRetirement = get(previousEmployee || {}, ["نوع التقاعد", "retirementType"]) === "employee-request" && retirementType === "regular"
    const retirementDate = revertingToLegalRetirement
      ? getLegalRetirementInputDate(formData.birthDate)
      : formData.retirementDate
    const savedFormData = retirementDate === formData.retirementDate ? formData : {...formData, retirementDate}
    const earlyRetirementError = getEarlyRetirementValidationError(savedFormData)
    if (earlyRetirementError) return alert(earlyRetirementError)
    const extensionType = savedFormData.extensionType || (hasMartyrExtension(savedFormData.adminOrder) ? "existing" : "")
    const extensionEligible = getExtensionEligibilityPrediction(savedFormData).eligible
    const existingExtensionType = previousEmployee && getExtensionType(previousEmployee)
    const previousExtensionDuration = get(previousEmployee || {}, ["مدة التمديد", "extensionDuration"])
    const previousExtensionDate = toInputDate(get(previousEmployee || {}, ["تاريخ التمديد", "تاریخ التمدید", "تاريخ التمديد امر اداري", "extensionDate"]))
    const extensionChanged = extensionType !== existingExtensionType
      || savedFormData.extensionDuration !== previousExtensionDuration
      || toInputDate(savedFormData.extensionDate) !== previousExtensionDate
    const hasExtensionDetails = Boolean(savedFormData.extensionDuration?.trim() || savedFormData.extensionDate)
    if (extensionChanged && hasExtensionDetails && !extensionType) {
      alert("اختر نوع التمديد قبل إدخال مدته أو تاريخه")
      return
    }
    if (extensionChanged && (extensionType || hasExtensionDetails) && !extensionEligible) {
      alert("لا يمكن إضافة التمديد أو تغيير مدته إلا خلال آخر 6 أشهر قبل موعد التقاعد")
      return
    }
    const extensionDuration = savedFormData.extensionDuration
    const adminOrder = extensionType ? "نعم" : "لا"
    const timestamp = new Date().toISOString()
    const newEmp={
      ...(previousEmployee || {}),
      "اسم الموظف":savedFormData.name,
      "رقم البصمة":savedFormData.id,
      "رقم الموظف":savedFormData.employeeNumber,
      "القسم":savedFormData.dept,
      "الشعبة":savedFormData.section,
      "الوحدة":savedFormData.unit,
      "تاريخ الميلاد":savedFormData.birthDate,
      "تاريخ التعيين":savedFormData.hireDate,
      "تاريخ التقاعد":retirementDate,
      retirementDate,
      retirementType,
      "نوع التقاعد":retirementType,
      "تاريخ التمديد":savedFormData.extensionDate,
      "تاریخ التمدید":savedFormData.extensionDate,
      "تاريخ التمديد امر اداري":savedFormData.extensionDate,
      extensionDate:savedFormData.extensionDate,
      "مدة التمديد":extensionDuration,
      extensionDuration,
      "نوع التمديد":extensionType,
      extensionType,
      "امر اداري":adminOrder,
      "تمديد":adminOrder,
      extension:adminOrder,
      adminOrder,
      "العنوان الوظيفي":savedFormData.jobTitle,
      "الدرجة الوظيفية":savedFormData.jobGrade,
      "المنصب الإداري":savedFormData.administrativePosition,
      "الصفة الإدارية":savedFormData.administrativePosition,
      administrativePosition:savedFormData.administrativePosition,
      managementPosition:savedFormData.administrativePosition,
      "رقم الهاتف":savedFormData.phone,
      "حالة الموظف":previousEmployee ? get(previousEmployee, ["حالة الموظف", "employmentStatus"]) || "داخل الشركة" : "داخل الشركة",
      createdBy: previousEmployee?.createdBy || currentUser.name,
      createdAt: previousEmployee?.createdAt || timestamp,
      updatedBy: currentUser.name,
      updatedAt: timestamp,
    };
    if(editIndex!==null){
      const updated=[...employees]
      updated[editIndex]=newEmp
      setEmployees(cleanAndFillData(updated))
      appendAuditLog([{
        action:"تعديل",
        employeeId:previousEmployee?.id,
        recordId:previousEmployee?.recordId || previousEmployee?.id,
        recordName:savedFormData.name,
        details:previousEmployee ? getEmployeeChangeDetails(previousEmployee, newEmp) : [],
      }])
      alert("تم التعديل بنجاح")
    } else {
      setEmployees(cleanAndFillData([...employees,newEmp]))
      appendAuditLog([{action:"إضافة",recordId:newEmp.id || savedFormData.id,recordName:savedFormData.name}])
      alert("تمت الاضافة بنجاح")
    }
    setShowForm(false); setEditIndex(null); setFormData(INITIAL_FORM_DATA)
  }

  const handleEditRow = (emp) => {
    if (!hasPermission("edit")) return alert("ليست لديك صلاحية تعديل القيود")
    const calculated = calculateRetirement(emp)
    setEditingId(emp.id)
    setEditData({
      ...emp,
      recordId: emp.id,
      name: get(emp, ["اسم الموظف", "الاسم", "name"]),
      id: get(emp, ["رقم البصمة", "رقم البصيخان", "fingerprint", "id"]),
      employeeNumber: get(emp, ["رقم الموظف", "employeeNumber"]),
      department: get(emp, ["القسم", "department"]),
      section: get(emp, ["الشعبة", "section"]),
      unit: get(emp, ["الوحدة", "الوحده", "unit"]),
      jobTitle: get(emp, ["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "المسمى الوظيفي", "jobTitle"]),
      jobGrade: get(emp, ["الدرجة الوظيفية", "الدرجة", "jobGrade", "grade"]),
      administrativePosition: get(emp, ["المنصب الإداري", "الصفة الإدارية", "administrativePosition", "managementPosition"]),
      phone: get(emp, ["رقم الهاتف", "الهاتف", "phone"]),
      age: calculated.age,
      adminOrder: hasMartyrExtension(get(emp, ["امر اداري", "تمديد", "extension"])) ? "نعم" : "لا",
      extensionType: getExtensionType(emp),
      extensionDate: toInputDate(get(emp, ["تاريخ التمديد", "تاریخ التمدید", "تاريخ التمديد امر اداري", "extensionDate"])),
      extensionDuration: get(emp, ["مدة التمديد", "extensionDuration"]),
      employmentStatus: get(emp, ["حالة الموظف", "employmentStatus"]) || "داخل الشركة",
      birthDate: toInputDate(get(emp, ["تاريخ الميلاد", "تاريخ الولادة", "birthDate"])),
      hireDate: toInputDate(get(emp, ["تاريخ التعيين", "hireDate"])),
      retirementDate: toInputDate(get(emp, ["تاريخ التقاعد", "retirementDate"])),
      retirementType: get(emp, ["نوع التقاعد", "retirementType"]) || "regular",
    })
  }

  const openEmployeeForm = (employee) => {
    if (!hasPermission("edit")) return alert("ليست لديك صلاحية تعديل القيود")
    const index = employees.findIndex(current => current.id === employee.id)
    if (index < 0) return alert("تعذر العثور على سجل الموظف")
    setEditIndex(index)
    setFormData({
      name: get(employee, ["اسم الموظف", "الاسم", "name"]),
      id: get(employee, ["رقم البصمة", "رقم البصيخان", "fingerprint", "id"]),
      employeeNumber: get(employee, ["رقم الموظف", "employeeNumber"]),
      dept: get(employee, ["القسم", "department"]),
      section: get(employee, ["الشعبة", "section"]),
      unit: get(employee, ["الوحدة", "الوحده", "unit"]),
      birthDate: toInputDate(get(employee, ["تاريخ الميلاد", "تاريخ الولادة", "birthDate"])),
      hireDate: toInputDate(get(employee, ["تاريخ التعيين", "hireDate"])),
      retirementDate: toInputDate(get(employee, ["تاريخ التقاعد", "retirementDate"])),
      retirementType: get(employee, ["نوع التقاعد", "retirementType"]) || "regular",
      extensionDate: toInputDate(get(employee, ["تاريخ التمديد", "تاریخ التمدید", "extensionDate"])),
      extensionDuration: get(employee, ["مدة التمديد", "extensionDuration"]),
      extensionType: getExtensionType(employee),
      adminOrder: hasMartyrExtension(get(employee, ["امر اداري", "تمديد", "extension"])) ? "نعم" : "لا",
      jobTitle: get(employee, ["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "jobTitle"]),
      jobGrade: get(employee, ["الدرجة الوظيفية", "الدرجة", "jobGrade", "grade"]),
      administrativePosition: get(employee, ["المنصب الإداري", "الصفة الإدارية", "administrativePosition", "managementPosition"]),
      employmentStatus: get(employee, ["حالة الموظف", "employmentStatus"]) || "داخل الشركة",
      phone: get(employee, ["رقم الهاتف", "الهاتف", "phone"]),
    })
    setShowForm(true)
  }

  const handleSaveEdit = () => {
    if (!hasPermission("edit")) return alert("ليست لديك صلاحية تعديل القيود")
    const originalEmployee = employees.find(employee => employee.id === editingId)
    if (!originalEmployee) return

    const retirementType = editData.retirementType || "regular"
    const revertingToLegalRetirement = get(originalEmployee, ["نوع التقاعد", "retirementType"]) === "employee-request"
      && retirementType === "regular"
    const retirementDate = revertingToLegalRetirement
      ? getLegalRetirementInputDate(editData.birthDate)
      : editData.retirementDate || ""
    const savedEditData = retirementDate === editData.retirementDate ? editData : {...editData, retirementDate}
    const originalExtensionDate = toInputDate(get(originalEmployee, ["تاريخ التمديد", "تاریخ التمدید", "تاريخ التمديد امر اداري", "extensionDate"]))
    const earlyRetirementError = getEarlyRetirementValidationError(savedEditData)
    if (earlyRetirementError) return alert(earlyRetirementError)
    const extensionType = savedEditData.extensionType || (hasMartyrExtension(savedEditData.adminOrder) ? "existing" : "")
    const extensionChanged = extensionType !== getExtensionType(originalEmployee)
      || savedEditData.extensionDuration !== get(originalEmployee, ["مدة التمديد", "extensionDuration"])
      || savedEditData.extensionDate !== originalExtensionDate
    const extensionEligible = getExtensionEligibilityPrediction(savedEditData).eligible
    const hasExtensionDetails = Boolean(savedEditData.extensionDuration?.trim() || savedEditData.extensionDate)
    if (extensionChanged && hasExtensionDetails && !extensionType) {
      alert("اختر نوع التمديد قبل إدخال مدته أو تاريخه")
      return
    }
    if (extensionChanged && (extensionType || hasExtensionDetails) && !extensionEligible) {
      alert("لا يمكن إضافة التمديد أو تغيير مدته إلا خلال آخر 6 أشهر قبل موعد التقاعد")
      return
    }

    const age = getNumber(savedEditData.age)
    const ageManuallyEdited = age !== calculateRetirement(originalEmployee).age || Boolean(originalEmployee.ageManuallyEdited)
    const adminOrder = extensionType ? "نعم" : "لا"
    const extensionDate = savedEditData.extensionDate || ""
    const extensionDuration = savedEditData.extensionDuration || ""
    const timestamp = new Date().toISOString()
    const updated = {
      ...savedEditData,
      id: originalEmployee.id,
      createdBy: originalEmployee.createdBy || "غير معروف",
      createdAt: originalEmployee.createdAt || "",
      updatedBy: currentUser.name,
      updatedAt: timestamp,
      age,
      ageManuallyEdited,
      extensionType,
      extensionDate,
      extensionDuration,
      name: savedEditData.name || "",
      fingerprint: savedEditData.id || "",
      employeeNumber: savedEditData.employeeNumber || "",
      department: savedEditData.department || "",
      section: savedEditData.section || "",
      unit: savedEditData.unit || "",
      jobTitle: savedEditData.jobTitle || "",
      jobGrade: savedEditData.jobGrade || "",
      administrativePosition: savedEditData.administrativePosition || "",
      managementPosition: savedEditData.administrativePosition || "",
      phone: savedEditData.phone || "",
      birthDate: savedEditData.birthDate || "",
      hireDate: savedEditData.hireDate || "",
      retirementDate,
      retirementType,
      extension: adminOrder,
      adminOrder,
      "تمديد": adminOrder,
      "تاریخ التمدید": extensionDate,
      "تاريخ التمديد امر اداري": extensionDate,
      "الصفة الإدارية": savedEditData.administrativePosition || "",
      "اسم الموظف": savedEditData.name || "",
      "رقم البصمة": savedEditData.id || "",
      "رقم الموظف": savedEditData.employeeNumber || "",
      "القسم": savedEditData.department || "",
      "الشعبة": savedEditData.section || "",
      "الوحدة": savedEditData.unit || "",
      "العنوان الوظيفي": savedEditData.jobTitle || "",
      "الدرجة الوظيفية": savedEditData.jobGrade || "",
      "المنصب الإداري": savedEditData.administrativePosition || "",
      "رقم الهاتف": savedEditData.phone || "",
      "العمر": age,
      "امر اداري": adminOrder,
      "نوع التمديد": extensionType,
      "مدة التمديد": extensionDuration,
      "تاريخ التمديد": extensionDate,
      "تاريخ الميلاد": savedEditData.birthDate || "",
      "تاريخ التعيين": savedEditData.hireDate || "",
      "تاريخ التقاعد": retirementDate,
      "نوع التقاعد": retirementType,
    }
    const nextEmployees = employees.map(employee => employee.id === editingId ? updated : employee)
    setEmployees(nextEmployees)
    const serialized = JSON.stringify(nextEmployees)
    localStorage.setItem(STORAGE_KEY, serialized)
    localStorage.setItem(LEGACY_STORAGE_KEY, serialized)
    appendAuditLog([{
      action:"تعديل",
      employeeId:originalEmployee.id,
      recordId:originalEmployee.recordId || originalEmployee.id,
      recordName:savedEditData.name || originalEmployee.name || originalEmployee["اسم الموظف"],
      details:getEmployeeChangeDetails(originalEmployee, updated),
    }])
    setEditingId(null)
    setEditData({})
  }

  const handleEditChange = (e) => {
    const {name, value} = e.target
    setEditData(previous => ({
      ...previous,
      [name]:value,
      ...(name === "retirementType" && value === "employee-request" && previous.retirementType !== "employee-request"
        ? {retirementDate:getTodayInputDate()}
        : name === "retirementType" && value === "regular" && previous.retirementType === "employee-request"
          ? {retirementDate:getLegalRetirementInputDate(previous.birthDate)}
          : {}),
    }))
  }

  const handleExtensionTypeChange = (extensionType, setter, previous) => setter({
    ...previous,
    extensionType,
    adminOrder:extensionType ? "نعم" : "لا",
    extensionDuration:extensionType ? previous.extensionDuration : "",
    extensionDate:extensionType ? previous.extensionDate : "",
  })

  const openEmployeeFormForOrganization = (category, entry) => {
    if (!hasPermission("create")) return alert("ليست لديك صلاحية إضافة قيود الموظفين")
    const name = category === "departments" ? entry : entry.name
    const department = category === "departments" ? name : entry.department || ""
    const section = category === "sections" ? name : category === "units" ? entry.section || "" : ""
    const unit = category === "units" ? name : ""
    setPage("employees")
    setShowChart(false)
    setEditIndex(null)
    setFormData({...INITIAL_FORM_DATA, dept:department, section, unit})
    setShowForm(true)
  }

  const openTransferModal = (employee, employmentStatus = "داخل الشركة") => {
    if (!hasPermission("edit")) return alert("ليست لديك صلاحية نقل قيود الموظفين")
    if (employee && calculateRetirement(employee).status !== "بالخدمة") {
      return alert("لا يمكن تسجيل النقل إلا للموظف الذي على رأس الخدمة. الموظف المتقاعد أو المسجل خارج الشركة غير مؤهل للنقل.")
    }
    if (!employee && !employees.some(current => calculateRetirement(current).status === "بالخدمة")) {
      return alert("لا يوجد موظفون على رأس الخدمة مؤهلون للنقل. تظهر هنا فقط سجلات الموظفين الذين لم يبلغوا تاريخ تقاعدهم وما زالوا داخل الشركة.")
    }
    setTransferData({
      employeeId:employee?.id || "",
      employmentStatus,
      department:get(employee, ["القسم", "department"]),
      section:get(employee, ["الشعبة", "section"]),
      unit:get(employee, ["الوحدة", "الوحده", "unit"]),
      date:toInputDate(new Date()),
      destinationCompany:"",
      reason:"",
    })
    setShowTransferModal(true)
  }

  const handleTransferEmployee = event => {
    event.preventDefault()
    if (!hasPermission("edit")) return alert("ليست لديك صلاحية نقل قيود الموظفين")
    const employee = employees.find(current => current.id === transferData.employeeId)
    if (!employee) return alert("اختر موظفًا مسجلًا لإتمام النقل")
    if (calculateRetirement(employee).status !== "بالخدمة") {
      return alert("لا يمكن تسجيل النقل إلا للموظف الذي على رأس الخدمة. الموظف المتقاعد أو المسجل خارج الشركة غير مؤهل للنقل.")
    }
    if (transferData.employmentStatus === "داخل الشركة" && !transferData.department) {
      return alert("اختر القسم الجديد للموظف")
    }
    if (!transferData.date) return alert("أدخل تاريخ النقل")
    if (transferData.employmentStatus === "خارج الشركة" && !transferData.destinationCompany.trim()) {
      return alert("أدخل اسم الشركة أو الجهة المنقول إليها الموظف")
    }

    const timestamp = new Date().toISOString()
    const externalTransfer = transferData.employmentStatus === "خارج الشركة"
    const nextEmployee = {
      ...employee,
      department:transferData.employmentStatus === "داخل الشركة" ? transferData.department : get(employee, ["القسم", "department"]),
      section:transferData.employmentStatus === "داخل الشركة" ? transferData.section : get(employee, ["الشعبة", "section"]),
      unit:transferData.employmentStatus === "داخل الشركة" ? transferData.unit : get(employee, ["الوحدة", "الوحده", "unit"]),
      "القسم":transferData.employmentStatus === "داخل الشركة" ? transferData.department : get(employee, ["القسم", "department"]),
      "الشعبة":transferData.employmentStatus === "داخل الشركة" ? transferData.section : get(employee, ["الشعبة", "section"]),
      "الوحدة":transferData.employmentStatus === "داخل الشركة" ? transferData.unit : get(employee, ["الوحدة", "الوحده", "unit"]),
      employmentStatus:transferData.employmentStatus,
      "حالة الموظف":transferData.employmentStatus,
      employmentStatusDate:transferData.date,
      "تاريخ تغيير الحالة":transferData.date,
      employmentStatusReason:transferData.reason.trim(),
      updatedBy:currentUser.name,
      updatedAt:timestamp,
    }
    if (externalTransfer) {
      const retirement = calculateRetirement(employee)
      const transferRecord = {
        id:`external-transfer-${Date.now()}-${Math.random().toString(36).slice(2)}`,
        employeeId:employee.id,
        recordId:employee.recordId || retirement.recordId,
        name:get(employee, ["اسم الموظف", "الاسم", "name"]),
        fingerprint:get(employee, ["رقم البصمة", "رقم البصيخان", "fingerprint"]),
        employeeNumber:get(employee, ["رقم الموظف", "employeeNumber"]),
        department:get(employee, ["القسم", "department"]),
        section:get(employee, ["الشعبة", "section"]),
        unit:get(employee, ["الوحدة", "الوحده", "unit"]),
        jobTitle:get(employee, ["العنوان الوظيفي", "العنوان الوظیفي", "الوظيفة", "Title", "jobTitle"]),
        jobGrade:get(employee, ["الدرجة الوظيفية", "الدرجة", "jobGrade", "grade"]),
        hireDate:get(employee, ["تاريخ التعيين", "hireDate"]),
        serviceDuration:getServiceDuration(get(employee, ["تاريخ التعيين", "hireDate"]), transferData.date),
        phone:get(employee, ["رقم الهاتف", "الهاتف", "phone"]),
        destinationCompany:transferData.destinationCompany.trim(),
        transferDate:transferData.date,
        reason:transferData.reason.trim(),
        transferredBy:currentUser.name,
        createdAt:timestamp,
      }
      setExternalTransfers(previous => [transferRecord, ...previous])
    }
    const nextEmployees = employees.map(current => current.id === employee.id ? nextEmployee : current)
    setEmployees(cleanAndFillData(nextEmployees))
    appendAuditLog([{
      action:transferData.employmentStatus === "داخل الشركة" ? "نقل موظف داخل الشركة" : "تسجيل نقل موظف خارج الشركة",
      employeeId:employee.id,
      recordId:employee.recordId || employee.id,
      recordName:get(employee, ["اسم الموظف", "الاسم", "name"]),
      details:[
        {field:"القسم",oldValue:get(employee, ["القسم", "department"]) || "—",newValue:nextEmployee["القسم"] || "—"},
        {field:"الشعبة",oldValue:get(employee, ["الشعبة", "section"]) || "—",newValue:nextEmployee["الشعبة"] || "—"},
        {field:"الوحدة",oldValue:get(employee, ["الوحدة", "الوحده", "unit"]) || "—",newValue:nextEmployee["الوحدة"] || "—"},
        {field:"حالة الموظف",oldValue:get(employee, ["حالة الموظف", "employmentStatus"]) || "داخل الشركة",newValue:transferData.employmentStatus},
        {field:"تاريخ تغيير الحالة",oldValue:get(employee, ["تاريخ تغيير الحالة", "employmentStatusDate"]) || "—",newValue:transferData.date || "—"},
        ...(externalTransfer ? [{field:"الجهة المنقول إليها",oldValue:"—",newValue:transferData.destinationCompany.trim()}] : []),
        {field:"سبب النقل",oldValue:get(employee, ["سبب النقل", "employmentStatusReason"]) || "—",newValue:transferData.reason.trim() || "—"},
      ],
    }])
    setShowTransferModal(false)
    alert(externalTransfer ? "تم حفظ النقل الخارجي وتحديث حالة الموظف" : "تم حفظ النقل الداخلي وتحديث بيانات الموظف")
  }

  const handleImportExcel = (e) => {
      if (!currentUser?.isAdmin) {
        e.target.value = null
        return alert("استيراد واستبدال البيانات متاح للأدمن فقط")
      }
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
          unit: row["الوحدة"] || row["الوحده"] || row.unit || "",
          birthDate,
          age: getNumber(row["العمر"]),
          hireDate,
          retirementDate,
          retirementType: row["نوع التقاعد"] || row.retirementType || "regular",
          serviceYears: getNumber(row["مدة خدمة"] || row["خدمة"] || row["سنوات الخدمة"]),
          extensionDate,
          extensionDuration: row["مدة التمديد"] || "",
          "اسم الموظف": name,
          "رقم البصمة": fingerprint,
          "القسم": department,
          "الشعبة": row["الشعبة"] || "",
          "الوحدة": row["الوحدة"] || row["الوحده"] || row.unit || "",
          "العنوان الوظيفي": jobTitle,
          "تاريخ الميلاد": birthDate,
          "تاريخ التعيين": hireDate,
          "تاريخ التقاعد": retirementDate,
          "نوع التقاعد": row["نوع التقاعد"] || row.retirementType || "regular",
          "سنوات الخدمة": getNumber(row["مدة خدمة"] || row["خدمة"] || row["سنوات الخدمة"]),
          "رقم الهاتف": phone,
          "صلة القرابة للشهيد": relation,
          "امر اداري": prediction === 1 ? "نعم" : (row["امر اداري"] || row["تمديد"] || row.extension || "لا")
        }
      }).filter(row => row.name)

      const timestamp = new Date().toISOString()
      const auditedRows = formatted.map(employee => ({
        ...employee,
        createdBy: currentUser.name,
        createdAt: timestamp,
        updatedBy: currentUser.name,
        updatedAt: timestamp,
      }))
      const cleaned = cleanAndFillData(auditedRows)
      setEmployees(cleaned)
      setOrganizationCatalog(previous => ({
        departments: uniqueValues([...previous.departments, ...cleaned.map(employee => get(employee, ["القسم", "department"]))]),
        sections: normalizeOrganizationEntries(previous.sections, cleaned, "sections"),
        units: normalizeOrganizationEntries(previous.units, cleaned, "units"),
      }))
      appendAuditLog([{action:"استيراد",recordId:"—",recordName:`${cleaned.length} موظف`}])
      setCurrentPage(0)
      setTableKey(Date.now())
      setImportMsg(`تم استيراد ${cleaned.length} موظف`)
    }

    reader.readAsArrayBuffer(file)
    e.target.value = null
  }

const handleExportExcel = () => {
  const rowsToExport = selectedRows.length > 0
    ? employees.filter(emp => selectedRows.includes(emp.id))
    : employees
  if (rowsToExport.length === 0) {
    return alert(selectedRows.length > 0 ? "تعذر العثور على الموظفين المحددين للتصدير" : "لا توجد بيانات")
  }

  const exportData = rowsToExport.map(emp => ({
    "ID": emp.recordId || get(emp, ['ID', 'recordId']), "رقم البصمة": emp.fingerprint, "اسم الموظف": emp.name,
    "رقم الموظف": emp.employeeNumber, "القسم": emp.department, "الشعبة": emp.section, "الوحدة": emp.unit,
    "العنوان الوظيفي": emp.jobTitle, "الدرجة الوظيفية": emp.jobGrade, "المنصب الإداري": emp.administrativePosition,
    "حالة الموظف": emp.employmentStatus, "تاريخ تغيير الحالة": emp.employmentStatusDate,
    "سبب النقل": emp.employmentStatusReason,
    "العمر": emp.age, "تاريخ الميلاد": emp.birthDate, "تاريخ التعيين": emp.hireDate, "تاريخ التقاعد": emp.retirementDate,
    "نوع التقاعد": emp.retirementType || "regular",
    "نوع التمديد": emp.extensionType, "أمر التمديد": emp["امر اداري"],
    "تاريخ التمديد": emp.extensionDate, "مدة التمديد": emp.extensionDuration,
    "أُدخل بواسطة": emp.createdBy || "غير معروف", "آخر تعديل بواسطة": emp.updatedBy || emp.createdBy || "غير معروف"
  }))

  const ws = XLSX.utils.json_to_sheet(exportData)
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, "الموظفين")
  XLSX.writeFile(wb, `المتقاعدين.xlsx`)
}

const handleDelete = (id) => {
  if (!hasPermission("delete")) return alert("ليست لديك صلاحية حذف القيود")
  if(window.confirm("متأكد تريد تحذف هذا الموظف؟")){
    const deletedEmployee = employees.find(emp => emp.id === id)
    setDeletedBackup({employees})
    setShowUndo(true)
    setEmployees(employees.filter(emp => emp.id !== id))
    if (deletedEmployee) appendAuditLog([{action:"حذف",recordId:deletedEmployee.recordId || deletedEmployee.id,recordName:get(deletedEmployee, ["اسم الموظف", "name"])}])
    window.clearTimeout(undoTimerRef.current)
    undoTimerRef.current = window.setTimeout(() => setShowUndo(false), 10000)
  }
}

const handleDeleteMultiple = () => {
  if (!hasPermission("delete")) return alert("ليست لديك صلاحية حذف القيود")
  if (!selectedRows.length || !window.confirm("متأكد تريد حذف الموظفين المحددين؟")) return
  const deletedEmployees = employees.filter(emp => selectedRows.includes(emp.id))
  setDeletedBackup({employees})
  setShowUndo(true)
  setEmployees(employees.filter(emp => !selectedRows.includes(emp.id)))
  appendAuditLog(deletedEmployees.map(employee => ({
    action:"حذف",
    recordId:employee.recordId || employee.id,
    recordName:get(employee, ["اسم الموظف", "name"]),
  })))
  setSelectedRows([])
  window.clearTimeout(undoTimerRef.current)
  undoTimerRef.current = window.setTimeout(() => setShowUndo(false), 10000)
}

const toggleSelectedRow = (id) => {
  setSelectedRows(rows => rows.includes(id) ? rows.filter(rowId => rowId !== id) : [...rows, id])
}

const toggleAllFilteredRows = (checked) => {
  const filteredIds = filtered.map(employee => employee.id)
  setSelectedRows(rows => checked
    ? [...new Set([...rows, ...filteredIds])]
    : rows.filter(rowId => !filteredIds.includes(rowId)))
}

const handleUndo = () => {
  if (!deletedBackup || !hasPermission("delete")) return
  const restoredIds = deletedBackup.employees
    .filter(employee => !employees.some(current => current.id === employee.id))
  appendAuditLog(restoredIds.map(employee => ({
    action:"استعادة بعد التراجع عن الحذف",
    recordId:employee.recordId || employee.id,
    recordName:get(employee, ["اسم الموظف", "name"]),
  })))
  setEmployees(deletedBackup.employees)
  setDeletedBackup(null)
  setShowUndo(false)
  window.clearTimeout(undoTimerRef.current)
}

const handlePrintMenuChange = (event) => {
  const value = event.target.value
  if (!value) return

  const [scope, action] = value.split('|')
  handlePrint(scope, action === 'preview')
  event.target.value = ""
}

const handlePrint = (scope, previewOnly = false) => {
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
  if (scope === 'audit') {
    if (!auditLog.length) return alert("لا يوجد سجل عمليات للطباعة")
    const auditBody = auditLog.map(entry => `<tr><td>${escapeHtml(entry.recordId)}</td><td>${escapeHtml(entry.recordName)}</td><td>${escapeHtml(entry.action)}</td><td>${escapeHtml(entry.actor)}</td><td>${escapeHtml(entry.timestamp ? new Date(entry.timestamp).toLocaleString('ar-IQ') : '')}</td></tr>`).join('')
    const auditWindow = window.open('', '_blank')
    if (!auditWindow) return
    auditWindow.document.write(`<html dir="rtl"><head><title>سجل عمليات المستخدمين</title><style>
      @page { size: auto landscape; margin: 8mm; }
      body { font-family: Tahoma, Arial, sans-serif; color: #111; }
      h2, p { text-align: center; }
      .digital-clock { margin: 8px auto 14px; text-align: center; font-weight: bold; direction: rtl; }
      table { width: 100%; border-collapse: collapse; font-size: 11px; }
      th, td { border: 1px solid #555; padding: 6px; text-align: center; }
      th { background: #00356f; color: #fff; }
      .print-actions { margin-bottom: 12px; }
      .print-footer { margin-top: 8px; text-align: left; font-size: 10px; }
      @media print { .print-actions { display: none; } th { -webkit-print-color-adjust: exact; print-color-adjust: exact; } }
    </style></head><body><div class="print-actions"><button type="button" onclick="window.close()">رجوع</button></div><h2>سجل عمليات المستخدمين</h2>${popupClockMarkup}<table><thead><tr><th>رقم القيد</th><th>اسم الموظف</th><th>العملية</th><th>نفذها</th><th>التاريخ والوقت</th></tr></thead><tbody>${auditBody}</tbody></table><footer class="print-footer">تم تنفيذ الطباعة بواسطة: ${escapeHtml(currentUser?.name)} | ${escapeHtml(new Date().toLocaleString('ar-IQ'))}</footer></body></html>`)
    auditWindow.document.close()
    auditWindow.onload = () => {
      auditWindow.focus()
      if (!previewOnly) auditWindow.print()
    }
    return
  }
  const printColumns = [
    {label: 'ID', value: (emp, calc) => calc.recordId},
    {label: 'رقم البصمة', value: (emp, calc) => calc.id || get(emp, ['fingerprint', 'رقم البصمة'])},
    {label: 'الاسم', value: (emp, calc) => calc.name},
    {label: 'رقم الموظف', value: emp => get(emp, ['رقم الموظف', 'employeeNumber'])},
    {label: 'القسم', value: (emp, calc) => calc.dept},
    {label: 'الشعبة', value: emp => get(emp, ['الشعبة', 'section'])},
    {label: 'الوحدة', value: emp => get(emp, ['الوحدة', 'الوحده', 'unit'])},
    {label: 'العنوان الوظيفي', value: (emp, calc) => calc.jobTitle},
    {label: 'الدرجة الوظيفية', value: emp => get(emp, ['الدرجة الوظيفية', 'الدرجة', 'jobGrade', 'grade'])},
    {label: 'المنصب الإداري', value: emp => get(emp, ['المنصب الإداري', 'الصفة الإدارية', 'administrativePosition'])},
    {label: 'حالة الموظف', value: emp => get(emp, ['حالة الموظف', 'employmentStatus']) || 'داخل الشركة'},
    {label: 'الهاتف', value: (emp, calc) => calc.phone},
    {label: 'تاريخ الميلاد', value: (emp, calc) => calc.birthDate},
    {label: 'تاريخ التعيين', value: (emp, calc) => calc.hireDate},
    {label: 'العمر', value: (emp, calc) => calc.age},
    {label: 'مدة الخدمة حتى اليوم', value: (emp, calc) => calc.serviceDuration},
    {label: 'المتبقي حتى التقاعد', value: (emp, calc) => calc.remainingServiceDuration},
    {label: 'الإجمالي المتوقع (الحالية + المتبقي)', value: (emp, calc) => calc.projectedServiceDuration},
    {label: 'تاريخ التقاعد', value: (emp, calc) => calc.newDate},
    {label: 'الحالة', value: (emp, calc) => calc.status},
    {label: 'التنبيه', value: (emp, calc) => calc.alertText || '—'},
    {label: 'تمديد', value: emp => get(emp, ['تمديد', 'extension', 'امر اداري']) || 'لا'},
    {label: 'نوع التمديد', value: emp => get(emp, ['نوع التمديد', 'extensionType'])},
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
    @page { size: auto landscape; margin: 5mm; }
    * { box-sizing: border-box; }
    html, body { width: 100%; }
    body { direction: rtl; font-family: Tahoma, Arial, sans-serif; margin: 0; color: #111; }
    .print-header { text-align: center; margin-bottom: 5px; }
    .print-footer { margin-top: 6px; text-align: left; font-size: 9px; }
    .digital-clock { margin: 2px auto 4px; font-size: 10px; font-weight: bold; }
    .print-logo { display: block; width: 58px; height: 58px; object-fit: contain; margin: 0 auto 2px; }
    .print-actions { display: flex; justify-content: flex-start; gap: 6px; margin-bottom: 6px; }
    .print-actions button { border: 0; border-radius: 5px; padding: 9px 16px; background: #00356f; color: #fff; font-weight: bold; cursor: pointer; }
    .print-actions .back-button { background: #64748b; }
    @media print { .print-actions { display: none; } }
    h2 { margin: 0 0 2px; font-size: 16px; }
    .meta { text-align: center; font-size: 9px; margin-bottom: 4px; }
    table { width: 100%; border-collapse: collapse; table-layout: auto; font-size: 8px; }
    th { background: #00356f; color: #fff; font-weight: bold; }
    th, td { border: 1px solid #555; padding: 2px 2px; text-align: center; white-space: normal; overflow: visible; overflow-wrap: anywhere; word-break: normal; line-height: 1.15; }
    tr { page-break-inside: avoid; }
    @media print {
      html, body { width: 100%; }
      table { width: 100%; }
      th, td { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    }
  </style></head><body><div class="print-actions">${previewOnly ? '<button type="button" onclick="window.print()">طباعة التقرير</button>' : ''}<button type="button" class="back-button" onclick="window.close()">رجوع للجدول</button></div><header class="print-header"><img class="print-logo" src="${LOGO_URL}" alt="شعار نظام إدارة المتقاعدين" onerror="this.style.display='none'"><h2>${scope === 'selected' ? 'تقرير الموظفين المحددين' : 'نظام إدارة المتقاعدين'}</h2>${popupClockMarkup}<div class="meta">عدد السجلات: ${rows.length} | تاريخ الطباعة: ${formatDate(new Date())}</div></header><table><thead><tr>${headers}</tr></thead><tbody>${body}</tbody></table><footer class="print-footer">تم تنفيذ الطباعة بواسطة: ${escapeHtml(currentUser?.name)} | ${escapeHtml(new Date().toLocaleString('ar-IQ'))}</footer></body></html>`)
  printWindow.document.close()
  printWindow.onload = () => {
    printWindow.focus()
    if (!previewOnly) printWindow.print()
  }
}

const handlePrintExternalTransfers = (previewOnly = false) => {
  if (!externalTransfers.length) return alert("لا توجد سجلات نقل خارج الشركة للطباعة")
  const escapeHtml = value => String(value ?? "—")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;")
  const columns = [
    ["رقم القيد", record => record.recordId],
    ["اسم الموظف", record => record.name],
    ["رقم البصمة", record => record.fingerprint],
    ["رقم الموظف", record => record.employeeNumber],
    ["الشركة / الجهة", record => record.destinationCompany],
    ["القسم / الشعبة / الوحدة", record => [record.department, record.section, record.unit].filter(Boolean).join(" / ")],
    ["العنوان الوظيفي", record => record.jobTitle],
    ["الدرجة الوظيفية", record => record.jobGrade],
    ["الهاتف", record => record.phone],
    ["تاريخ التعيين", record => formatDate(parseDate(record.hireDate))],
    ["مدة الخدمة وقت النقل", record => record.serviceDuration],
    ["تاريخ النقل", record => formatDate(parseDate(record.transferDate))],
    ["سبب النقل", record => record.reason],
  ]
  const rows = externalTransfers.map(record =>
    `<tr>${columns.map(([, value]) => `<td>${escapeHtml(value(record))}</td>`).join("")}</tr>`
  ).join("")
  const headers = columns.map(([label]) => `<th>${escapeHtml(label)}</th>`).join("")
  const printWindow = window.open("", "_blank")
  if (!printWindow) return alert("تعذر فتح نافذة الطباعة. تحقق من السماح بالنوافذ المنبثقة.")
  printWindow.document.write(`<html dir="rtl"><head><title>سجل النقل خارج الشركة</title><style>
    @page { size: landscape; margin: 6mm; }
    * { box-sizing: border-box; }
    body { direction: rtl; font-family: Tahoma, Arial, sans-serif; margin: 0; color: #111; }
    .print-actions { display: flex; gap: 6px; margin-bottom: 6px; }
    .print-actions button { border: 0; border-radius: 4px; padding: 6px 12px; background: #00356f; color: #fff; font-weight: bold; cursor: pointer; }
    .print-actions .back-button { background: #64748b; }
    .print-footer { margin-top: 6px; text-align: left; font-size: 9px; }
    h2 { margin: 0 0 3px; text-align: center; font-size: 15px; }
    p { margin: 0 0 6px; text-align: center; font-size: 9px; }
    table { width: 100%; border-collapse: collapse; table-layout: auto; font-size: 8px; }
    th, td { border: 1px solid #555; padding: 2px; text-align: center; overflow-wrap: anywhere; line-height: 1.15; }
    th { background: #00356f; color: white; }
    tr { page-break-inside: avoid; }
    @media print { .print-actions { display: none; } th { -webkit-print-color-adjust: exact; print-color-adjust: exact; } }
  </style></head><body>
    <div class="print-actions">${previewOnly ? '<button type="button" onclick="window.print()">طباعة السجل</button>' : ""}<button type="button" class="back-button" onclick="window.close()">رجوع</button></div>
    <h2>سجل النقل خارج الشركة</h2>
    <p>عدد السجلات: ${externalTransfers.length} | تاريخ الطباعة: ${escapeHtml(formatDate(new Date()))}</p>
    <table><thead><tr>${headers}</tr></thead><tbody>${rows}</tbody></table>
    <footer class="print-footer">تم تنفيذ الطباعة بواسطة: ${escapeHtml(currentUser?.name)} | ${escapeHtml(new Date().toLocaleString("ar-IQ"))}</footer>
  </body></html>`)
  printWindow.document.close()
  printWindow.onload = () => {
    printWindow.focus()
    if (!previewOnly) printWindow.print()
  }
}

  const resetData = () => {
    if (!currentUser?.isAdmin) return alert("إعادة تعيين البيانات متاحة للأدمن فقط")
    if (confirm("مسح كل البيانات؟")) {
      const resetEntry = {
        action:"إعادة تعيين جميع بيانات الموظفين",
        recordId:"—",
        recordName:"جميع القيود",
        actor:currentUser.name,
        timestamp:new Date().toISOString(),
      }
      localStorage.setItem(AUDIT_LOG_KEY, JSON.stringify([resetEntry, ...auditLog]))
      localStorage.removeItem(STORAGE_KEY)
      localStorage.removeItem(LEGACY_STORAGE_KEY)
      window.location.reload()
    }
  }

  const getAgeChartData = () => {
    const total = employees.length
    const employeesWithAge = employees.map(employee => {
      const retirement = calculateRetirement(employee)
      const age = retirement.age > 0
        ? retirement.age
        : parseEmployeeAge(get(employee, ["العمر", "Age", "age"]))
      return {age, hasExtension: retirement.hasExtension}
    })
    const ranges = {
      'أقل من 30 سنة': employeesWithAge.filter(({age}) => age !== null && age < 30).length,
      '30-40': employeesWithAge.filter(({age}) => age !== null && age >= 30 && age <= 40).length,
      '41-50': employeesWithAge.filter(({age}) => age > 40 && age <= 50).length,
      '51-60': employeesWithAge.filter(({age}) => age > 50 && age <= 60).length,
      '61+ لديهم تمديد': employeesWithAge.filter(({age, hasExtension}) => age > 60 && hasExtension).length,
      'غير محدد': employeesWithAge.filter(({age}) => age === null).length,
    }

    return Object.keys(ranges).map(name => ({
      name,
      count: ranges[name],
      percent: (total ? (ranges[name] / total) * 100 : 0).toFixed(1),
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
  const availableSections = organizationCatalog.sections
    .filter(entry => !entry.department || entry.department === formData.dept)
  const availableUnits = organizationCatalog.units
    .filter(entry => isOrganizationUnitAvailable(entry, formData.dept, formData.section))
  const analyticsEmployees = employees
    .map(employee => ({employee, details: calculateRetirement(employee)}))
    .filter(({details}) => !analyticsDepartment || (details.dept || 'غير محدد') === analyticsDepartment)
  const analyticsTotal = analyticsEmployees.length
  const analyticsUnder30Employees = analyticsEmployees
    .filter(({details}) => details.age > 0 && details.age < 30)
  const analyticsExtensionCount = analyticsEmployees.filter(({details}) => details.hasExtension).length
  const analyticsSummary = [
    {label: 'بالخدمة', count: analyticsEmployees.filter(({details}) => details.status === 'بالخدمة').length},
    {label: 'لديهم تمديد', count: analyticsExtensionCount},
    {label: 'تحتاج بيانات', count: analyticsEmployees.filter(({details}) => details.status !== 'بالخدمة' && details.status !== 'متقاعد').length},
  ]
  const analyticsHighlights = [
    {label: 'تقاعد خلال 6 أشهر', count: analyticsEmployees.filter(({details}) => details.daysLeft > 0 && details.daysLeft <= 180).length},
  ]
  const analyticsChartData = analyticsSummary.map(({label, count}) => ({
    name: label,
    count,
    percent: analyticsTotal ? ((count / analyticsTotal) * 100).toFixed(1) : '0.0',
  }))

  if(!loggedIn) return(
    <div style={{display:'flex',alignItems:'center',justifyContent:'center',minHeight:'100vh',background:'#F5F5F5'}}>
      <div style={{background:'white',padding:30,borderRadius:10,width:350,textAlign:'center',boxShadow:'0 4px 12px rgba(0,0,0,0.1)'}}>
        <img src={LOGO_URL} style={{width:100,marginBottom:10}} alt="Logo"/>
        <h3 style={{color:'black',fontWeight:'bold',marginBottom:20}}>نظام إدارة المتقاعدين</h3>
        <form onSubmit={handleLogin} style={{display:'flex',flexDirection:'column',gap:12}}>
          <input type="text" value={email} onChange={e=>setEmail(e.target.value)} placeholder="اسم المستخدم أو بريد الأدمن" required style={{padding:12,border:'1px solid #ccc',borderRadius:5}}/>
          <input type="password" value={password} onChange={e=>setPassword(e.target.value)} placeholder="كلمة المرور" required style={{padding:12,border:'1px solid #ccc',borderRadius:5}}/>
          <button style={{padding:12,background:'#002D62',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>دخول</button>
        </form>
        <p style={{marginTop:20,fontSize:12,color:'#666'}}>{DESIGNER_SIGNATURE}</p>
      </div>
    </div>
  )

  return(
    <div className="app-container" data-theme={theme} style={{padding:12,direction:'rtl',background:'#F5F5F5',minHeight:'100vh',paddingBottom:70}}>
      <div className="app-main-header" style={{display:'flex',justifyContent:'space-between',alignItems:'center',background:'#002D62',color:'white',padding:'15px 25px',borderRadius:10,marginBottom:20}}>
        <div style={{display:'flex',alignItems:'center',gap:15}}><img src={LOGO_URL} style={{width:50,height:50}} alt="Logo"/><h2 style={{margin:0,color:'white',fontWeight:'bold'}}>نظام إدارة المتقاعدين</h2></div>
        <div>
          <DigitalClock />
          <button type="button" className="theme-toggle" onClick={()=>setTheme(current=>current === "dark" ? "light" : "dark")} aria-label={theme === "dark" ? "تفعيل العرض النهاري" : "تفعيل العرض الليلي"}>
            {theme === "dark" ? "العرض النهاري" : "العرض الليلي"}
          </button>
          <button onClick={()=>setShowChart(true)} style={{marginLeft:10,padding:'8px 15px',background:'white',color:'#002D62',border:'none',borderRadius:5,cursor:'pointer'}}>تقرير التحليل الذكي</button>
          <button onClick={()=>{setShowChart(false);setPage("retired")}} style={{marginLeft:10,padding:'8px 15px',background:'#d9f7e8',color:'#176b45',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>ملف المتقاعدين</button>
          {currentUser?.isAdmin && <button onClick={()=>setShowAddModal(true)} style={{marginLeft:10,padding:'8px 15px',background:'#6c757d',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}}>إدارة المستخدمين</button>}
          {currentUser?.isAdmin && <button onClick={()=>{setShowChart(false);setPage("organization")}} style={{marginLeft:10,padding:'8px 15px',background:'#198754',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}}>الهيكل التنظيمي</button>}
          {currentUser?.isAdmin
            ? <button type="button" onClick={handleLogout} style={{marginLeft:8,padding:'8px 16px',background:'white',color:'#002D62',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>تبديل الأدمن</button>
            : <button type="button" onClick={handleLogout} style={{marginLeft:8,padding:'8px 16px',background:'white',color:'#002D62',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>تبديل المستخدم</button>}
          <button onClick={handleLogout} style={{padding:'8px 16px',background:'#D32F2F',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>تسجيل الخروج</button>
        </div>
      </div>
      {!currentUser?.isAdmin && <div className="user-switcher" style={{display:'flex',justifyContent:'space-between',alignItems:'center',gap:10,flexWrap:'wrap',background:'#fff',padding:10,borderRadius:8,marginBottom:15,boxShadow:'0 1px 4px rgba(0,0,0,0.08)'}}>
        <span>المستخدم الحالي: <b>{currentUser?.name}</b></span>
      </div>}

      {page === "employees" && <div className="screenshot-alert-bar">
        <span><i className="alert-dot alert-dot-red" /> حرج</span>
        <b>|</b>
        <span><i className="alert-dot alert-dot-orange" /> تنبيه</span>
        <b>|</b>
        <span><i className="alert-dot alert-dot-yellow" /> قريب</span>
        <b>|</b>
        <span>الحفظ تلقائي</span>
      </div>}

      {page === "organization" && currentUser?.isAdmin && (
        <section className="organization-panel">
          <header className="organization-header">
            <div>
              <h3>إدارة الهيكل التنظيمي</h3>
              <p>استحدث الأقسام والشُعب والوحدات لتظهر ضمن اختيارات بيانات الموظفين.</p>
            </div>
            <button type="button" onClick={()=>setPage("employees")}>رجوع إلى الموظفين</button>
          </header>
          <div className="organization-categories">
            {Object.entries(organizationLabels).map(([category,label]) => (
              <form key={category} className="organization-category" onSubmit={event=>{event.preventDefault();addOrganizationValue(category)}}>
                <h4>{label}</h4>
                {(category === "sections" || category === "units") && (
                  <label className="organization-parent-field">
                    القسم التابع له (اختياري)
                    <select
                      value={organizationInputs[`${category}Department`]}
                      onChange={event=>setOrganizationInputs(previous=>({
                        ...previous,
                        [`${category}Department`]:event.target.value,
                        ...(category === "units" && previous.unitsSection && !organizationCatalog.sections.some(section =>
                          section.name === previous.unitsSection && (!section.department || section.department === event.target.value)
                        ) ? {unitsSection:""} : {}),
                      }))}
                    >
                      <option value="">مستقلة / غير مرتبطة بقسم</option>
                      {organizationCatalog.departments.map(department=><option key={department} value={department}>{department}</option>)}
                    </select>
                  </label>
                )}
                {category === "units" && (
                  <label className="organization-parent-field">
                    الشعبة التابعة لها (اختياري)
                    <select
                      value={organizationInputs.unitsSection}
                      onChange={event=>setOrganizationInputs(previous=>{
                        const section = event.target.value
                        const parentSection = organizationCatalog.sections.find(entry =>
                          entry.name === section && (!previous.unitsDepartment || !entry.department || entry.department === previous.unitsDepartment)
                        )
                        return {
                          ...previous,
                          unitsSection:section,
                          ...(parentSection?.department ? {unitsDepartment:parentSection.department} : {}),
                        }
                      })}
                    >
                      <option value="">مستقلة / غير مرتبطة بشعبة</option>
                      {uniqueValues(organizationCatalog.sections
                        .filter(section => !organizationInputs.unitsDepartment || !section.department || section.department === organizationInputs.unitsDepartment)
                        .map(section => section.name))
                        .map(section=><option key={section} value={section}>{section}</option>)}
                    </select>
                  </label>
                )}
                <div className="organization-add-row">
                  <input
                    value={organizationInputs[category]}
                    onChange={event=>setOrganizationInputs(previous=>({...previous,[category]:event.target.value}))}
                    placeholder={`اسم ${label} الجديد`}
                    maxLength={100}
                    required
                  />
                  <button type="submit">استحداث</button>
                </div>
                <p>المسجل: {organizationCatalog[category].length}</p>
                {organizationCatalog[category].length
                  ? <ul>{organizationCatalog[category].map(value => {
                    const name = category === "departments" ? value : value.name
                    const parent = category !== "departments" && value.department
                    const employeeTarget = category === "departments"
                      ? {department:name,section:"",unit:""}
                      : category === "sections"
                        ? {department:value.department || "",section:name,unit:""}
                        : {department:value.department || "",section:value.section || "",unit:name}
                    return <li key={category === "departments" ? value : `${value.name}-${value.department}-${value.section || ""}`}>
                      <div className="organization-entry">
                        <span>{name}</span>
                        {hasPermission("create") && (
                          <button
                            type="button"
                            onClick={()=>openEmployeeFormForOrganization(category, category === "departments" ? name : {...value, ...employeeTarget})}
                          >إضافة قيد موظف</button>
                        )}
                        {category !== "departments" && (
                          <select
                            aria-label={`القسم التابع له ${name}`}
                            value={parent || ""}
                            onChange={event=>updateOrganizationDepartment(category,value,event.target.value)}
                          >
                            <option value="">مستقلة / غير مرتبطة بقسم</option>
                            {organizationCatalog.departments.map(department=><option key={department} value={department}>{department}</option>)}
                          </select>
                        )}
                        {category === "units" && (
                          <select
                            aria-label={`الشعبة التابعة لها الوحدة ${name}`}
                            value={value.section || ""}
                            onChange={event=>updateOrganizationSection(value,event.target.value)}
                          >
                            <option value="">مستقلة / غير مرتبطة بشعبة</option>
                            {uniqueValues(organizationCatalog.sections
                              .filter(section => !value.department || !section.department || section.department === value.department)
                              .map(section => section.name))
                              .map(section=><option key={section} value={section}>{section}</option>)}
                          </select>
                        )}
                        <button
                          type="button"
                          className="organization-delete-button"
                          aria-label={`حذف ${label} ${name}`}
                          onClick={()=>deleteOrganizationValue(category,value)}
                        >حذف</button>
                      </div>
                    </li>
                  })}</ul>
                  : <p>لا توجد أسماء مسجلة بعد.</p>}
              </form>
            ))}
          </div>
        </section>
      )}
      {page === "organization" && !currentUser?.isAdmin && <p role="alert">إدارة الهيكل التنظيمي متاحة للأدمن فقط.</p>}

      {showAddModal && (
        <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.5)',display:'flex',justifyContent:'center',alignItems:'center',zIndex:1100,padding:16}}>
          <div className="user-management-modal" style={{background:'#fff',padding:20,borderRadius:8,width:'min(650px, calc(100vw - 32px))',maxHeight:'90vh',overflowY:'auto',boxShadow:'0 5px 15px rgba(0,0,0,0.3)'}}>
            <h3 style={{marginTop:0}}>إدارة المستخدمين والصلاحيات</h3>
            <form autoComplete="off" onSubmit={event=>{event.preventDefault();handleAddUser()}}>
              <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit, minmax(180px, 1fr))',gap:8}}>
                <input type="text" name="new-account-name" autoComplete="off" required placeholder="الاسم الكامل" value={newUser.name} onChange={e=>setNewUser({...newUser,name:e.target.value})} style={{padding:8,border:'1px solid #ccc',borderRadius:4}} />
                <input type="text" name="new-account-username" autoComplete="off" required placeholder="اسم الدخول" value={newUser.username} onChange={e=>setNewUser({...newUser,username:e.target.value})} style={{padding:8,border:'1px solid #ccc',borderRadius:4}} />
                <label style={{display:'flex',gap:6,alignItems:'center'}}>
                  <input type={showNewUserPassword ? "text" : "password"} name="new-account-password" autoComplete="new-password" required minLength={8} placeholder="كلمة المرور المؤقتة" value={newUser.password} onChange={e=>setNewUser({...newUser,password:e.target.value})} style={{minWidth:0,flex:1,padding:8,border:'1px solid #ccc',borderRadius:4}} />
                  <button type="button" onClick={()=>setShowNewUserPassword(visible=>!visible)} aria-label={showNewUserPassword ? "إخفاء كلمة المرور" : "إظهار كلمة المرور"} style={{padding:'7px 9px',border:'1px solid #ccc',borderRadius:4,cursor:'pointer'}}>{showNewUserPassword ? "إخفاء" : "إظهار"}</button>
                </label>
                <input type={showNewUserPassword ? "text" : "password"} name="new-account-password-confirmation" autoComplete="new-password" required minLength={8} placeholder="تأكيد كلمة المرور" value={newUser.passwordConfirmation} onChange={e=>setNewUser({...newUser,passwordConfirmation:e.target.value})} style={{padding:8,border:'1px solid #ccc',borderRadius:4}} />
              </div>
            <p style={{fontSize:13,color:'#555'}}>سيُطلب من المستخدم تغيير كلمة المرور المؤقتة عند أول دخول.</p>
            <div style={{display:'flex',gap:16,flexWrap:'wrap',margin:'12px 0'}}>
              {[["create","إدخال"],["edit","تعديل"],["delete","حذف"]].map(([permission,label]) => (
                <label key={permission}>
                  <input type="checkbox" checked={newUser.permissions[permission]} onChange={event=>setNewUser({...newUser,permissions:{...newUser.permissions,[permission]:event.target.checked}})} /> {label}
                </label>
              ))}
            </div>
              <button type="submit" style={{padding:'8px 16px',background:'#28a745',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}}>إنشاء المستخدم</button>
            </form>
            <h4>الحسابات والصلاحيات</h4>
            {users.length === 0 ? <p>لا توجد حسابات مستخدمين بعد.</p> : users.map(user => (
              <div key={user.id} style={{display:'flex',alignItems:'center',gap:12,flexWrap:'wrap',borderTop:'1px solid #ddd',padding:'10px 0'}}>
                <span style={{minWidth:150}}><b>{user.name}</b> ({user.username})</span>
                <div aria-label={`صلاحيات ${user.name}`} style={{display:'flex',alignItems:'center',gap:12,flexWrap:'wrap',flex:1}}>
                  {[["create","إدخال"],["edit","تعديل"],["delete","حذف القيود"]].map(([permission,label]) => (
                    <label key={permission}>
                      <input type="checkbox" checked={Boolean(user.permissions?.[permission])} onChange={event=>handleUserPermissionChange(user.id,permission,event.target.checked)} /> {label}
                    </label>
                  ))}
                </div>
                <div aria-label={`إجراءات حساب ${user.name}`} style={{borderRight:'1px solid #ddd',paddingRight:12}}>
                  <button type="button" onClick={()=>handleDeleteUser(user.id)} aria-label={`حذف المستخدم ${user.name}`} title={`حذف حساب ${user.name}`} style={{padding:'7px 12px',background:'#d32f2f',color:'#fff',border:0,borderRadius:4,cursor:'pointer',fontWeight:'bold'}}>حذف المستخدم</button>
                </div>
              </div>
            ))}
            <section aria-labelledby="admin-management-title" style={{borderTop:'2px solid #ddd',marginTop:16,paddingTop:12}}>
              <h4 id="admin-management-title">إدارة حسابات الأدمن</h4>
              <form autoComplete="off" onSubmit={event=>{event.preventDefault();handleAddAdmin()}}>
                <div style={{display:'grid',gridTemplateColumns:'repeat(auto-fit, minmax(180px, 1fr))',gap:8}}>
                  <input type="text" name="new-admin-name" autoComplete="off" required placeholder="اسم الأدمن" value={newAdmin.name} onChange={event=>setNewAdmin(previous=>({...previous,name:event.target.value}))} style={{padding:8,border:'1px solid #ccc',borderRadius:4}} />
                  <input type="email" name="new-admin-email" autoComplete="off" required placeholder="البريد الإلكتروني للدخول" value={newAdmin.email} onChange={event=>setNewAdmin(previous=>({...previous,email:event.target.value}))} style={{padding:8,border:'1px solid #ccc',borderRadius:4}} />
                  <label style={{display:'flex',gap:6,alignItems:'center'}}>
                    <input type={showNewAdminPassword ? "text" : "password"} name="new-admin-password" autoComplete="new-password" required minLength={8} placeholder="كلمة المرور (8 أحرف على الأقل)" value={newAdmin.password} onChange={event=>setNewAdmin(previous=>({...previous,password:event.target.value}))} style={{minWidth:0,flex:1,padding:8,border:'1px solid #ccc',borderRadius:4}} />
                    <button type="button" onClick={()=>setShowNewAdminPassword(visible=>!visible)} aria-label={showNewAdminPassword ? "إخفاء كلمة المرور" : "إظهار كلمة المرور"} style={{padding:'7px 9px',border:'1px solid #ccc',borderRadius:4,cursor:'pointer'}}>{showNewAdminPassword ? "إخفاء" : "إظهار"}</button>
                  </label>
                  <input type={showNewAdminPassword ? "text" : "password"} name="new-admin-password-confirmation" autoComplete="new-password" required minLength={8} placeholder="تأكيد كلمة المرور" value={newAdmin.passwordConfirmation} onChange={event=>setNewAdmin(previous=>({...previous,passwordConfirmation:event.target.value}))} style={{padding:8,border:'1px solid #ccc',borderRadius:4}} />
                </div>
                <p style={{fontSize:13,color:'#555'}}>كلمات مرور الأدمن الجديد تُحفظ بعد تشفيرها.</p>
                <button type="submit" style={{padding:'8px 16px',background:'#198754',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}}>إضافة أدمن</button>
              </form>
              <h4>حسابات الأدمن المسجلة</h4>
              {adminAccounts.map(account => {
                const accountId = account.id || `admin-${account.email.toLowerCase()}`
                const isCurrentAccount = accountId === currentUser?.id
                return (
                  <div key={accountId} style={{display:'flex',alignItems:'center',justifyContent:'space-between',gap:12,flexWrap:'wrap',borderTop:'1px solid #ddd',padding:'10px 0'}}>
                    <span><b>{account.name}</b> ({account.email}){isCurrentAccount ? " — الحساب الحالي" : ""}</span>
                    <button
                      type="button"
                      onClick={()=>handleDeleteAdmin(accountId)}
                      disabled={isCurrentAccount || adminAccounts.length <= 1}
                      aria-label={`حذف حساب الأدمن ${account.name}`}
                      style={{padding:'7px 12px',background:isCurrentAccount || adminAccounts.length <= 1 ? '#aaa' : '#d32f2f',color:'#fff',border:0,borderRadius:4,cursor:isCurrentAccount || adminAccounts.length <= 1 ? 'not-allowed' : 'pointer',fontWeight:'bold'}}
                    >حذف الأدمن</button>
                  </div>
                )
              })}
            </section>
            <div style={{display:'flex',justifyContent:'flex-end',marginTop:12}}>
              <button type="button" onClick={()=>setShowAddModal(false)} style={{padding:'8px 16px',background:'#6c757d',color:'#fff',border:'none',borderRadius:5,cursor:'pointer'}}>إغلاق</button>
            </div>
          </div>
        </div>
      )}

      {showPasswordChange && (
        <div style={{position:'fixed',inset:0,background:'rgba(0,0,0,0.65)',display:'flex',justifyContent:'center',alignItems:'center',zIndex:1200,padding:16}}>
          <form onSubmit={handleChangePassword} style={{background:'#fff',padding:24,borderRadius:8,width:'min(400px, calc(100vw - 32px))',display:'flex',flexDirection:'column',gap:12}}>
            <h3 style={{margin:0}}>تغيير كلمة المرور</h3>
            <p style={{margin:0}}>يجب تغيير كلمة المرور المؤقتة قبل استخدام النظام.</p>
            <input type="password" minLength={8} required placeholder="كلمة المرور الجديدة" value={passwordChange.password} onChange={event=>setPasswordChange({...passwordChange,password:event.target.value})} style={{padding:10,border:'1px solid #ccc',borderRadius:5}} />
            <input type="password" minLength={8} required placeholder="تأكيد كلمة المرور" value={passwordChange.confirmation} onChange={event=>setPasswordChange({...passwordChange,confirmation:event.target.value})} style={{padding:10,border:'1px solid #ccc',borderRadius:5}} />
            <button type="submit" style={{padding:10,background:'#002D62',color:'#fff',border:0,borderRadius:5,cursor:'pointer'}}>تحديث كلمة المرور</button>
          </form>
        </div>
      )}

      {showForm && (
        <div className="employee-form-overlay">
          <div className="employee-form-modal" data-theme={theme}>
            <h3>{editIndex !== null ? 'تعديل' : 'إضافة'} موظف</h3>
            <div className="employee-form-fields">
              <input placeholder="الاسم" value={formData.name} onChange={e => setFormData({...formData, name: e.target.value})} />
              <input placeholder="رقم البصمة" value={formData.id} onChange={e => setFormData({...formData, id: e.target.value})} />
              <input placeholder="رقم الموظف" value={formData.employeeNumber} onChange={e => setFormData({...formData, employeeNumber: e.target.value})} />
              <select aria-label="القسم" value={formData.dept} onChange={event => {
                const department = event.target.value
                setFormData(previous => {
                  const section = previous.section && organizationCatalog.sections.some(entry=>entry.name === previous.section && (!entry.department || entry.department === department)) ? previous.section : ""
                  return {
                    ...previous,
                    dept:department,
                    section,
                    unit:previous.unit && organizationCatalog.units.some(entry=>entry.name === previous.unit && isOrganizationUnitAvailable(entry, department, section)) ? previous.unit : "",
                  }
                })
              }}>
                <option value="">اختر القسم (اختياري)</option>
                {uniqueValues([...organizationCatalog.departments, formData.dept]).map(value=><option key={value} value={value}>{value}</option>)}
              </select>
              <select aria-label="الشعبة" value={formData.section} onChange={event => {
                const section = event.target.value
                setFormData(previous => ({
                  ...previous,
                  section,
                  unit:previous.unit && organizationCatalog.units.some(entry =>
                    entry.name === previous.unit && isOrganizationUnitAvailable(entry, previous.dept, section)
                  ) ? previous.unit : "",
                }))
              }}>
                <option value="">اختر الشعبة (اختياري)</option>
                {uniqueValues([...availableSections.map(entry=>entry.name), formData.section]).map(value=><option key={value} value={value}>{value}</option>)}
              </select>
              <select aria-label="الوحدة" value={formData.unit} onChange={e => setFormData({...formData, unit: e.target.value})}>
                <option value="">اختر الوحدة (اختياري)</option>
                {uniqueValues([...availableUnits.map(entry=>entry.name), formData.unit]).map(value=><option key={value} value={value}>{value}</option>)}
              </select>
              <label className="employee-form-date-field" htmlFor="employee-birth-date">
                <span>تاريخ الميلاد</span>
                <input id="employee-birth-date" type="date" value={formData.birthDate} onChange={e => setFormData({...formData, birthDate: e.target.value})} />
              </label>
              <label className="employee-form-date-field" htmlFor="employee-hire-date">
                <span>تاريخ التعيين</span>
                <input id="employee-hire-date" type="date" value={formData.hireDate} onChange={e => setFormData({...formData, hireDate: e.target.value})} />
              </label>
              <select aria-label="نوع التقاعد" value={formData.retirementType} onChange={e => {
                const retirementType = e.target.value
                setFormData(previous => ({
                  ...previous,
                  retirementType,
                  ...(retirementType === "employee-request" && previous.retirementType !== "employee-request"
                    ? {retirementDate:getTodayInputDate()}
                    : retirementType === "regular" && previous.retirementType === "employee-request"
                      ? {retirementDate:getLegalRetirementInputDate(previous.birthDate)}
                      : {}),
                }))
              }}>
                <option value="regular">تقاعد حسب السن القانوني</option>
                <option value="employee-request">تقاعد بطلب الموظف قبل السن القانوني</option>
              </select>
              <label className="employee-form-date-field" htmlFor="employee-retirement-date">
                <span>تاريخ التقاعد</span>
                <input id="employee-retirement-date" type="date" value={formData.retirementDate} onChange={e => setFormData({...formData, retirementDate: e.target.value})} />
              </label>
              {formData.retirementType === "employee-request" && (
                <p style={{gridColumn:"1 / -1",fontSize:13,margin:"0",color:"#555"}}>
                  أدخل تاريخ التقاعد الذي طلبه الموظف في الحقل أعلاه، ويجب أن يسبق بلوغه سن التقاعد.
                </p>
              )}
              <label className="employee-form-date-field" htmlFor="employee-extension-date">
                <span>تاريخ التمديد</span>
                <input id="employee-extension-date" type="date" value={formData.extensionDate} onChange={e => setFormData({...formData, extensionDate: e.target.value})} />
              </label>
              <input
                placeholder="مدة التمديد بالسنوات (مثال: 5 سنوات، 6 أشهر = 0.5)"
                title="تحدد هذه القيمة طول التمديد بعد تاريخ التقاعد، ولا تمنح أهلية التمديد. يمكن إضافة التمديد أو تغيير مدته خلال آخر 6 أشهر قبل التقاعد فقط."
                value={formData.extensionDuration}
                onChange={e => setFormData({...formData, extensionDuration: e.target.value})}
              />
              <small style={{gridColumn:"1 / -1",color:"#555",fontSize:12}}>
                مدة التمديد تحدد عدد السنوات المضافة بعد التقاعد؛ أما الأهلية فتتحقق بشكل مستقل، ويسمح بإضافة التمديد أو تغيير مدته خلال آخر 6 أشهر قبل موعد التقاعد فقط.
              </small>
              <input placeholder="العنوان الوظيفي" value={formData.jobTitle} onChange={e => setFormData({...formData, jobTitle: e.target.value})} />
              <input placeholder="الدرجة الوظيفية" value={formData.jobGrade} onChange={e => setFormData({...formData, jobGrade: e.target.value})} />
              <select aria-label="المنصب الإداري" value={formData.administrativePosition} onChange={e => setFormData({...formData, administrativePosition: e.target.value})}>
                <option value="">لا يوجد منصب إداري</option>
                <option value="مدير فرع">مدير فرع</option>
                <option value="مدير هيئة">مدير هيئة</option>
              </select>
              <input placeholder="الهاتف" value={formData.phone} onChange={e => setFormData({...formData, phone: e.target.value})} />
              <select aria-label="نوع التمديد" value={formData.extensionType} onChange={event => {
                const extensionType = event.target.value
                handleExtensionTypeChange(extensionType, setFormData, formData)
              }}>
                <option value="">لا يوجد تمديد</option>
                <option value="existing">تمديد اعتيادي (حسب الأمر الإداري)</option>
              </select>
            </div>
            <p style={{color:getExtensionEligibilityPrediction(formData).eligible ? '#2e7d32' : '#b71c1c',fontSize:13,margin:'8px 0'}}>
              {getExtensionEligibilityPrediction(formData).eligible
                  ? `تنبؤ الأهلية: مؤهل للتمديد، متبقي ${getExtensionEligibilityPrediction(formData).daysLeft} يومًا على التقاعد`
                : 'غير مؤهل لإضافة التمديد أو تغيير مدته؛ يسمح بذلك خلال آخر 6 أشهر قبل التقاعد فقط'}
            </p>
            <div className="employee-form-actions">
              <button type="button" onClick={handleSave}>حفظ</button>
              <button type="button" onClick={() => {setShowForm(false); setEditIndex(null)}}>إلغاء</button>
            </div>
          </div>
        </div>
      )}

      {showTransferModal && (
        <div className="employee-form-overlay">
          <form className="employee-form-modal" data-theme={theme} onSubmit={handleTransferEmployee}>
            <h3>{transferData.employmentStatus === "خارج الشركة" ? "نقل موظف إلى خارج الشركة" : "نقل الموظف داخل الشركة"}</h3>
            <div className="employee-form-fields">
              <select
                required
                aria-label="الموظف المراد نقله"
                value={transferData.employeeId}
                onChange={event => {
                  const employee = employees.find(current => current.id === event.target.value)
                  setTransferData(previous => ({
                    ...previous,
                    employeeId:event.target.value,
                    department:get(employee, ["القسم", "department"]),
                    section:get(employee, ["الشعبة", "section"]),
                    unit:get(employee, ["الوحدة", "الوحده", "unit"]),
                  }))
                }}
              >
                <option value="">اختر الموظف</option>
                {employees
                  .filter(employee => calculateRetirement(employee).status === "بالخدمة")
                  .map(employee => (
                  <option key={employee.id} value={employee.id}>
                    {get(employee, ["اسم الموظف", "الاسم", "name"])} — {get(employee, ["رقم البصمة", "fingerprint"])}
                  </option>
                ))}
              </select>
              {!employees.some(employee => calculateRetirement(employee).status === "بالخدمة") && (
                <p role="status" style={{gridColumn:"1 / -1",margin:0,color:"#8a4b08"}}>
                  لا يوجد موظفون على رأس الخدمة مؤهلون للنقل حاليًا.
                </p>
              )}
              <select
                aria-label="حالة الموظف بعد النقل"
                value={transferData.employmentStatus}
                onChange={event=>setTransferData(previous=>({...previous,employmentStatus:event.target.value}))}
              >
                <option value="داخل الشركة">نقل / تحديث قسم داخل الشركة</option>
                <option value="خارج الشركة">نقل الموظف خارج الشركة</option>
              </select>
              {transferData.employmentStatus === "خارج الشركة" && (
                <input
                  required
                  aria-label="الشركة أو الجهة المنقول إليها"
                  placeholder="اسم الشركة أو الجهة المنقول إليها"
                  value={transferData.destinationCompany}
                  onChange={event=>setTransferData(previous=>({...previous,destinationCompany:event.target.value}))}
                />
              )}
              {transferData.employmentStatus === "داخل الشركة" && (
                <>
                  <select
                    required
                    aria-label="القسم الجديد"
                    value={transferData.department}
                    onChange={event=>setTransferData(previous=>({
                      ...previous,
                      department:event.target.value,
                      section:"",
                      unit:"",
                    }))}
                  >
                    <option value="">اختر القسم الجديد</option>
                    {uniqueValues([...organizationCatalog.departments, transferData.department]).map(department=><option key={department} value={department}>{department}</option>)}
                  </select>
                  <select
                    aria-label="الشعبة الجديدة"
                    value={transferData.section}
                    onChange={event=>setTransferData(previous=>({...previous,section:event.target.value,unit:""}))}
                  >
                    <option value="">بدون شعبة</option>
                    {uniqueValues([...organizationCatalog.sections
                      .filter(entry=>!entry.department || entry.department === transferData.department)
                      .map(entry=>entry.name), transferData.section])
                      .map(section=><option key={section} value={section}>{section}</option>)}
                  </select>
                  <select
                    aria-label="الوحدة الجديدة"
                    value={transferData.unit}
                    onChange={event=>setTransferData(previous=>({...previous,unit:event.target.value}))}
                  >
                    <option value="">بدون وحدة</option>
                    {uniqueValues([...organizationCatalog.units
                      .filter(entry=>isOrganizationUnitAvailable(entry, transferData.department, transferData.section))
                      .map(entry=>entry.name), transferData.unit])
                      .map(unit=><option key={unit} value={unit}>{unit}</option>)}
                  </select>
                </>
              )}
              <label className="employee-form-date-field" htmlFor="employee-movement-date">
                <span>تاريخ النقل / تغيير الحالة</span>
                <input id="employee-movement-date" type="date" required value={transferData.date} onChange={event=>setTransferData(previous=>({...previous,date:event.target.value}))} />
              </label>
              <input
                placeholder="ملاحظات أو سبب النقل (اختياري)"
                value={transferData.reason}
                onChange={event=>setTransferData(previous=>({...previous,reason:event.target.value}))}
              />
            </div>
            <div className="employee-form-actions">
              <button type="submit">حفظ النقل</button>
              <button type="button" onClick={()=>setShowTransferModal(false)}>إلغاء</button>
            </div>
          </form>
        </div>
      )}

      {page==="employees" && !showChart && <div key={tableKey} className="employees-panel" style={{background:'white',padding:20,borderRadius:10,boxShadow:'0 2px 8px rgba(0,0,0,0.1)'}}>
        <div className="employees-table-layout">
        <div className="employees-toolbar" style={{display:'flex',gap:10,marginBottom:15,flexWrap:'wrap',alignItems:'center'}}>
          {hasPermission("create") && <button onClick={()=>{setShowForm(true);setEditIndex(null);setFormData(INITIAL_FORM_DATA)}} style={{padding:'8px 15px',background:'#002D62',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>إضافة قيد جديد</button>}
          <div className="employees-transfer-actions">
            {hasPermission("edit") && <>
              <button type="button" title="يفتح نموذج تسجيل نقل الموظف إلى جهة خارج الشركة" onClick={()=>openTransferModal(undefined, "خارج الشركة")} style={{padding:'8px 15px',background:'#087f8c',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>نقل موظف خارج الشركة</button>
              <button type="button" title="يفتح نموذج تحديث قسم الموظف داخل الشركة" onClick={()=>openTransferModal()} style={{padding:'8px 15px',background:'#087f8c',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>نقل داخل الشركة</button>
            </>}
            <button type="button" onClick={()=>{setShowChart(false);setPage("externalTransfers")}} style={{padding:'8px 15px',background:'#52616b',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>سجل النقل خارج الشركة ({externalTransfers.length})</button>
          </div>
          <button onClick={runSmartAnalysis} style={{padding:'8px 15px',background:'#9C27B0',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>التحليل الذكي</button>
          <button onClick={()=>{setShowRetiredOnly(!showRetiredOnly);if(!showRetiredOnly)setShowUnder30Only(false);setCurrentPage(0)}} style={{padding:'8px 15px',background:showRetiredOnly?'#4CAF50':'#607D8B',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>{showRetiredOnly?'عرض الكل':'عرض المتقاعدين فقط'}</button>
          <button onClick={()=>{setShowUnder30Only(!showUnder30Only);if(!showUnder30Only)setShowRetiredOnly(false);setCurrentPage(0)}} style={{padding:'8px 15px',background:showUnder30Only?'#4CAF50':'#607D8B',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>{showUnder30Only?'عرض كل الأعمار':`أقل من 30 سنة (${under30Employees.length})`}</button>
          {hasPermission("delete") && selectedRows.length > 0 && <button onClick={handleDeleteMultiple} style={{padding:'8px 15px',background:'#D32F2F',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>حذف المحدد {selectedRows.length}</button>}
          {hasPermission("delete") && showUndo && <button onClick={handleUndo} style={{padding:'8px 15px',background:'#FF9800',color:'white',border:'none',borderRadius:5,cursor:'pointer',fontWeight:'bold'}}>تراجع عن الحذف 10ث</button>}
          <select onChange={handlePrintMenuChange} defaultValue="" style={{padding:'8px 12px',border:'1px solid #00356f',borderRadius:6,color:'#00356f',background:'#f8f9fb',fontWeight:'bold',minWidth:200,cursor:'pointer'}}>
            <option value="">الطباعة والمعاينة</option>
            <option value="all|print">طباعة الكل (اختر حجم الورق من نافذة الطباعة)</option>
            <option value="all|preview">معاينة الكل</option>
            <option value="audit|preview" disabled={auditLog.length === 0}>معاينة سجل العمليات</option>
            {selectedRows.length > 0 && <option value="selected|print">طباعة المحدد (اختر حجم الورق من نافذة الطباعة)</option>}
            {selectedRows.length > 0 && <option value="selected|preview">عرض المحدد معًا (معاينة قبل الطباعة)</option>}
          </select>
          <input placeholder="البحث بـ ID أو رقم البصمة أو الاسم" value={searchTerm} onChange={e=>{setSearchTerm(e.target.value);setCurrentPage(0)}} style={{padding:8,width:250,border:'1px solid #ccc',borderRadius:5}}/>
          <select value={deptFilter} onChange={e=>{setDeptFilter(e.target.value);setSectionFilter("");setUnitFilter("");setCurrentPage(0)}} style={{padding:8,border:'1px solid #ccc',borderRadius:5}}><option value="">كل الأقسام</option>{[...new Set(employees.map(e=>calculateRetirement(e).dept))].filter(Boolean).map(d=><option key={d}>{d}</option>)}</select>
          <select value={sectionFilter} onChange={e=>{setSectionFilter(e.target.value);setUnitFilter("");setCurrentPage(0)}} style={{padding:8,border:'1px solid #ccc',borderRadius:5}}><option value="">كل الشُعب</option>{uniqueValues(employees
            .filter(employee => !deptFilter || calculateRetirement(employee).dept === deptFilter)
            .map(employee => get(employee, ["الشعبة", "section"])))
            .map(section=><option key={section} value={section}>{section}</option>)}</select>
          <select value={unitFilter} onChange={e=>{setUnitFilter(e.target.value);setCurrentPage(0)}} style={{padding:8,border:'1px solid #ccc',borderRadius:5}}><option value="">كل الوحدات</option>{uniqueValues([
            ...employees
              .filter(employee => (!deptFilter || calculateRetirement(employee).dept === deptFilter)
                && (!sectionFilter || get(employee, ["الشعبة", "section"]) === sectionFilter))
              .map(employee => get(employee, ["الوحدة", "الوحده", "unit"])),
            ...organizationCatalog.units
              .filter(entry => !deptFilter || !entry.department || entry.department === deptFilter)
              .filter(entry => !sectionFilter || !entry.section || entry.section === sectionFilter)
              .map(entry => entry.name),
          ]).map(unit=><option key={unit} value={unit}>{unit}</option>)}</select>
          <button onClick={handleExportExcel} className="btn bg-green-600 text-white px-4 py-2 rounded cursor-pointer">
  تصدير Excel {selectedRows.length > 0? `(المحدد ${selectedRows.length})` : '(الكل)'}
</button>

          {currentUser?.isAdmin && <button onClick={resetData} style={{padding:'8px 15px',background:'#f44336',color:'white',border:'none',borderRadius:5,cursor:'pointer'}}>إعادة تعيين</button>}
          {currentUser?.isAdmin && <label className="btn bg-blue-500 text-white px-4 py-2 rounded cursor-pointer" style={{padding:'8px 15px',background:'#2196F3',color:'white',borderRadius:5,cursor:'pointer'}}>
            استيراد CSV / Excel
            <input type="file" ref={fileInputRef} accept=".csv,.xlsx,.xls,text/csv" onChange={handleImportExcel} hidden />
          </label>}
        </div>

        <div className="employees-data-area">
        {importMsg && <div style={{background:'#C8E6C9',color:'#2E7D32',padding:10,borderRadius:5,marginBottom:10,textAlign:'center',fontWeight:'bold'}}>{importMsg}</div>}
        <div className="employees-table-wrapper" style={{overflowX:'auto',overflowY:'visible',maxHeight:'none',border:'1px solid #ddd',borderRadius:8,width:'100%'}}>
          <table key={tableKey} className="retirement-table">
            <thead>
              <tr>
                <th>
                  <input
                    type="checkbox"
                    aria-label="تحديد كل نتائج التصفية"
                    checked={filtered.length > 0 && filtered.every(employee => selectedRows.includes(employee.id))}
                    onChange={event => toggleAllFilteredRows(event.target.checked)}
                  />
                </th>
                <th>ID</th>
                <th>رقم البصمة</th>
                <th>اسم الموظف</th>
                <th>رقم الموظف</th>
                <th>القسم</th>
                <th>الشعبة</th>
                <th>الوحدة</th>
                <th>العنوان الوظيفي</th>
                <th>الهاتف</th>
                <th>تاريخ الميلاد</th>
                <th>تاريخ التعيين</th>
                <th>العمر</th>
                <th>مدة الخدمة الحالية</th>
                <th>تاريخ التقاعد</th>
                <th>الحالة</th>
                <th>المتبقي حتى التقاعد</th>
                <th>الإجمالي المتوقع (الحالية + المتبقي)</th>
                <th>التنبؤ خلال سنة</th>
                <th>التنبيه</th>
                <th>تمديد</th>
                <th>مدة التمديد</th>
                <th>أُدخل بواسطة</th>
                <th>آخر تعديل بواسطة</th>
                <th>إجراءات</th>
              </tr>
            </thead>
            <tbody>
              {filtered.length === 0 ? (
                <tr><td colSpan="25" className="empty-row">لا توجد بيانات. استورد ملف CSV أو Excel أو استخدم البحث</td></tr>
              ) : (
                pageEmployees.map((emp, idx) => {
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
                      <td>
                        {editingId === emp.id ? (
                          <input name="employeeNumber" value={editData.employeeNumber || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '90px'}} />
                        ) : (
                          get(emp, ['رقم الموظف', 'employeeNumber']) || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <select name="department" value={editData.department || ''} onChange={event=>{
                            const department = event.target.value
                            setEditData(previous=>{
                              const section = previous.section && organizationCatalog.sections.some(entry=>entry.name === previous.section && (!entry.department || entry.department === department)) ? previous.section : ""
                              return {
                                ...previous,
                                department,
                                section,
                                unit:previous.unit && organizationCatalog.units.some(entry=>entry.name === previous.unit && isOrganizationUnitAvailable(entry, department, section)) ? previous.unit : "",
                              }
                            })
                          }} style={{padding: '4px 6px', width: '140px'}}>
                            <option value="">بدون قسم</option>
                            {uniqueValues([...organizationCatalog.departments, editData.department]).map(value=><option key={value} value={value}>{value}</option>)}
                          </select>
                        ) : (
                          calc.dept || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <select name="section" value={editData.section || ''} onChange={event=>{
                            const section = event.target.value
                            setEditData(previous=>({
                              ...previous,
                              section,
                              unit:previous.unit && organizationCatalog.units.some(entry =>
                                entry.name === previous.unit && isOrganizationUnitAvailable(entry, previous.department, section)
                              ) ? previous.unit : "",
                            }))
                          }} style={{padding: '4px 6px', width: '140px'}}>
                            <option value="">بدون شعبة</option>
                            {uniqueValues([...organizationCatalog.sections.filter(entry=>!entry.department || entry.department === editData.department).map(entry=>entry.name), editData.section]).map(value=><option key={value} value={value}>{value}</option>)}
                          </select>
                        ) : (
                          get(emp, ['الشعبة', 'section']) || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <select name="unit" value={editData.unit || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}}>
                            <option value="">بدون وحدة</option>
                            {uniqueValues([...organizationCatalog.units
                              .filter(entry=>isOrganizationUnitAvailable(entry, editData.department, editData.section))
                              .map(entry=>entry.name), editData.unit]).map(value=><option key={value} value={value}>{value}</option>)}
                          </select>
                        ) : (
                          get(emp, ['الوحدة', 'الوحده', 'unit']) || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="jobTitle" value={editData.jobTitle || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '140px'}} />
                        ) : (
                          calc.jobTitle || '—'
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="phone" value={editData.phone || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '110px'}} />
                        ) : (
                          calc.phone || '—'
                        )}
                      </td>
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
                          <>
                            <select name="retirementType" value={editData.retirementType || "regular"} onChange={handleEditChange} aria-label="نوع التقاعد">
                              <option value="regular">حسب السن القانوني</option>
                              <option value="employee-request">بطلب الموظف قبل السن</option>
                            </select>
                            <input name="retirementDate" type="date" value={editData.retirementDate || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '120px'}} />
                          </>
                        ) : (
                          <>
                            {calc.newDate || '—'}
                            {emp.retirementType === "employee-request" && <span style={{display:"block",fontSize:12,color:"#8a4b08"}}>بطلب الموظف</span>}
                          </>
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="status" value={editData.status || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '90px'}} />
                        ) : (
                          <span className={`status-pill ${calc.status === 'متقاعد' ? 'retired' : calc.status === 'خارج الشركة' ? 'outside' : 'active'}`}>
                            {calc.status || '—'}
                          </span>
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input name="remainingText" value={editData.remainingText || ''} onChange={handleEditChange} style={{padding: '4px 6px', width: '110px'}} />
                        ) : (
                          calc.remainingServiceDuration || '—'
                        )}
                      </td>
                      <td>{calc.projectedServiceDuration || '—'}</td>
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
                      <td>
                        {editingId === emp.id ? (
                          <div className="extension-edit-fields">
                            <select
                              name="extensionType"
                              value={editData.extensionType || ""}
                              onChange={event=>handleExtensionTypeChange(event.target.value, setEditData, editData)}
                              aria-label="نوع التمديد"
                            >
                              <option value="">لا يوجد تمديد</option>
                              <option value="existing">تمديد اعتيادي</option>
                            </select>
                            <input name="extensionDate" type="date" value={editData.extensionDate || ''} onChange={handleEditChange} aria-label="تاريخ التمديد" />
                            <span style={{color:getExtensionEligibilityPrediction(editData).eligible ? '#2e7d32' : '#b71c1c',fontSize:12}}>
                              {getExtensionEligibilityPrediction(editData).eligible
                                ? `تنبؤ الأهلية: مؤهل (${getExtensionEligibilityPrediction(editData).daysLeft} يومًا)`
                                : 'غير مؤهل لإضافة التمديد أو تغيير مدته خارج آخر 6 أشهر'}
                            </span>
                          </div>
                        ) : (
                          <>
                            <span>{get(emp, ['امر اداري', 'تمديد', 'extension']) || 'لا'}</span>
                            {get(emp, ['تاريخ التمديد', 'تاریخ التمدید', 'تاريخ التمديد امر اداري', 'extensionDate']) && <span className="extension-date">{get(emp, ['تاريخ التمديد', 'تاریخ التمدید', 'تاريخ التمديد امر اداري', 'extensionDate'])}</span>}
                            <span className={calc.extensionEligibility.eligible ? "extension-alert" : ""} style={{display:'block',color:calc.extensionEligibility.eligible ? '#b71c1c' : '#666',fontSize:12}}>
                              {calc.extensionEligibility.eligible
                                ? 'التنبؤ: مؤهل للتمديد (التقاعد خلال 6 أشهر)'
                                : 'التنبؤ: غير مؤهل للتمديد حاليًا'}
                            </span>
                          </>
                        )}
                      </td>
                      <td>
                        {editingId === emp.id ? (
                          <input
                            name="extensionDuration"
                            value={editData.extensionDuration || ''}
                            onChange={handleEditChange}
                            aria-label="مدة التمديد"
                            title="تحدد مدة التمديد بعد التقاعد. لا يمكن إضافة التمديد أو تغيير مدته إلا خلال آخر 6 أشهر قبل التقاعد."
                            placeholder="سنوات (مثال: 5 أو 0.5)"
                          />
                        ) : (
                          get(emp, ['مدة التمديد', 'extensionDuration']) || '—'
                        )}
                      </td>
                      <td>{emp.createdBy || 'غير معروف'}</td>
                      <td>{emp.updatedBy || emp.createdBy || 'غير معروف'}</td>
                      <td>
                        {editingId === emp.id ? (
                          <>
                            {hasPermission("edit") && <button type="button" onClick={handleSaveEdit} style={{background: '#28a745', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>حفظ</button>}
                            <button type="button" onClick={() => { setEditingId(null); setEditData({}) }} style={{background: '#6c757d', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>إلغاء</button>
                          </>
                        ) : (
                          <>
                            {hasPermission("edit") && <button type="button" onClick={() => handleEditRow(emp)} style={{background: '#ff9800', color: '#111', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>تعديل</button>}
                            {hasPermission("edit") && <button type="button" onClick={() => openEmployeeForm(emp)} style={{background: '#0277bd', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>تعديل تفصيلي</button>}
                            {hasPermission("edit") && <button type="button" onClick={() => openTransferModal(emp)} style={{background: '#087f8c', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>نقل</button>}
                            {hasPermission("delete") && <button type="button" onClick={() => handleDelete(emp.id)} style={{background: '#f44336', color: '#fff', border: 'none', padding: '6px 12px', cursor: 'pointer'}}>حذف</button>}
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

        <nav className="employees-pagination" aria-label="صفحات الموظفين">
          <button type="button" onClick={() => setCurrentPage(displayPage - 1)} disabled={displayPage === 0}>
            السابق
          </button>
          <span aria-live="polite">
            عرض {firstVisibleRecord} - {lastVisibleRecord} من {filtered.length} | الصفحة {displayPage + 1} من {totalPages}
          </span>
          <button type="button" onClick={() => setCurrentPage(displayPage + 1)} disabled={displayPage >= totalPages - 1}>
            التالي
          </button>
        </nav>
        </div>
        </div>

      </div>}

      {page === "externalTransfers" && !showChart && (
        <section className="retired-page-panel" aria-labelledby="external-transfers-title">
          <header className="retired-page-header">
            <div>
              <span className="retired-page-eyebrow">حركات الموظفين</span>
              <h2 id="external-transfers-title">سجل النقل خارج الشركة</h2>
              <p>سجل مستقل يحتفظ ببيانات الموظف والجهة المنقول إليها ومدة خدمته وقت النقل.</p>
            </div>
            <button type="button" onClick={()=>setPage("employees")}>العودة إلى الموظفين</button>
          </header>
          <div className="retired-page-content">
            <section className="retired-page-section" aria-label="حركات النقل الخارجي">
              <div className="retired-section-heading">
                <h3>عمليات النقل المسجلة</h3>
                <div style={{display:"flex",alignItems:"center",gap:6,flexWrap:"wrap"}}>
                  <span>{externalTransfers.length} سجل</span>
                  <button type="button" disabled={!externalTransfers.length} onClick={()=>handlePrintExternalTransfers(true)}
                    style={{padding:"5px 9px",border:0,borderRadius:5,background:externalTransfers.length ? "#087f8c" : "#94a3b8",color:"#fff",cursor:externalTransfers.length ? "pointer" : "not-allowed"}}>
                    معاينة
                  </button>
                  <button type="button" disabled={!externalTransfers.length} onClick={()=>handlePrintExternalTransfers(false)}
                    style={{padding:"5px 9px",border:0,borderRadius:5,background:externalTransfers.length ? "#1b5e20" : "#94a3b8",color:"#fff",cursor:externalTransfers.length ? "pointer" : "not-allowed"}}>
                    طباعة
                  </button>
                </div>
              </div>
              <div className="retired-data-table-wrapper">
                <table className="retired-data-table">
                  <thead>
                    <tr>
                      <th>#</th>
                      <th>رقم القيد</th>
                      <th>اسم الموظف</th>
                      <th>رقم البصمة</th>
                      <th>رقم الموظف</th>
                      <th>الشركة / الجهة</th>
                      <th>القسم / الشعبة / الوحدة</th>
                      <th>العنوان الوظيفي</th>
                      <th>الدرجة الوظيفية</th>
                      <th>الهاتف</th>
                      <th>تاريخ التعيين</th>
                      <th>مدة الخدمة وقت النقل</th>
                      <th>تاريخ النقل</th>
                      <th>سبب النقل</th>
                      <th>سجلها</th>
                    </tr>
                  </thead>
                  <tbody>
                    {externalTransfers.length === 0 ? (
                      <tr><td colSpan="15" className="retired-empty-state">لا توجد عمليات نقل خارج الشركة مسجلة.</td></tr>
                    ) : externalTransfers.map((record, index) => (
                      <tr key={record.id || `${record.employeeId}-${record.transferDate}-${index}`}>
                        <td>{index + 1}</td>
                        <td>{record.recordId || "—"}</td>
                        <td className="retired-employee-name">{record.name || "—"}</td>
                        <td>{record.fingerprint || "—"}</td>
                        <td>{record.employeeNumber || "—"}</td>
                        <td>{record.destinationCompany || "—"}</td>
                        <td>{[record.department, record.section, record.unit].filter(Boolean).join(" / ") || "—"}</td>
                        <td>{record.jobTitle || "—"}</td>
                        <td>{record.jobGrade || "—"}</td>
                        <td>{record.phone || "—"}</td>
                        <td>{formatDate(parseDate(record.hireDate))}</td>
                        <td>{record.serviceDuration || "—"}</td>
                        <td>{formatDate(parseDate(record.transferDate))}</td>
                        <td>{record.reason || "—"}</td>
                        <td>{record.transferredBy || "—"}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        </section>
      )}

      {page === "retired" && !showChart && (
        <section className="retired-page-panel" aria-labelledby="retired-page-title">
          <header className="retired-page-header">
            <div>
              <span className="retired-page-eyebrow">إدارة شؤون المتقاعدين</span>
              <h2 id="retired-page-title">ملف الموظفين المتقاعدين</h2>
              <p>بيانات المحالين بعد بلوغ السن القانوني وسجل التغييرات المسجلة على ملفاتهم.</p>
            </div>
            <button type="button" onClick={()=>setPage("employees")}>العودة إلى الموظفين</button>
          </header>
          <div className="retired-page-content">
            <div className="retired-summary-grid">
              <article className="retired-summary-card">
                <span>عدد الموظفين المتقاعدين</span>
                <strong>{retiredEmployees.length}</strong>
              </article>
              <article className="retired-summary-card changes">
                <span>التغييرات المسجلة لنتائج البحث</span>
                <strong>{retiredAuditEntries.length}</strong>
              </article>
              <label className="retired-search">
                <span>البحث في ملفات المتقاعدين</span>
                <input
                  type="search"
                  value={retiredSearchTerm}
                  onChange={event=>setRetiredSearchTerm(event.target.value)}
                  placeholder="الاسم أو رقم البصمة أو القسم"
                />
              </label>
            </div>

            <section className="retired-page-section" aria-labelledby="retired-directory-title">
              <div className="retired-section-heading">
                <div>
                  <h3 id="retired-directory-title">بيانات المتقاعدين</h3>
                  <p>تُحتسب الإحالة بحسب تاريخ التقاعد المعتمد بعد تطبيق التمديد إن وجد.</p>
                </div>
                <span>{filteredRetiredEmployees.length} سجل</span>
              </div>
              <div className="retired-data-table-wrapper">
                <table className="retired-data-table">
                  <thead>
                    <tr>
                      <th>#</th>
                      <th>رقم القيد</th>
                      <th>اسم الموظف</th>
                      <th>رقم البصمة</th>
                      <th>القسم / الشعبة</th>
                      <th>العنوان الوظيفي</th>
                      <th>العمر</th>
                      <th>تاريخ التقاعد</th>
                      <th>مدة الخدمة</th>
                      <th>آخر تحديث</th>
                      {hasPermission("edit") && <th>إجراءات</th>}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredRetiredEmployees.length === 0 ? (
                      <tr><td colSpan={hasPermission("edit") ? 11 : 10} className="retired-empty-state">لا توجد سجلات مطابقة للبحث</td></tr>
                    ) : filteredRetiredEmployees.map((employee, index) => {
                      const retirement = calculateRetirement(employee)
                      return (
                        <tr key={employee.id || index}>
                          <td>{index + 1}</td>
                          <td>{retirement.recordId}</td>
                          <td className="retired-employee-name">{retirement.name || "—"}</td>
                          <td>{retirement.id || "—"}</td>
                          <td>{[retirement.dept, get(employee, ["الشعبة", "section"])].filter(Boolean).join(" / ") || "—"}</td>
                          <td>{retirement.jobTitle || "—"}</td>
                          <td>{retirement.age || "—"}</td>
                          <td>{retirement.newDate || "—"}</td>
                          <td>{retirement.serviceDuration || "—"}</td>
                          <td>{employee.updatedAt ? new Date(employee.updatedAt).toLocaleDateString("ar-IQ") : "—"}</td>
                          {hasPermission("edit") && (
                            <td>
                              <button type="button" className="retired-edit-button" onClick={()=>openEmployeeForm(employee)}>
                                تعديل / إضافة تمديد
                              </button>
                            </td>
                          )}
                        </tr>
                      )
                    })}
                  </tbody>
                </table>
              </div>
            </section>

            <section className="retired-page-section retired-changes-section" aria-labelledby="retired-changes-title">
              <div className="retired-section-heading">
                <div>
                  <h3 id="retired-changes-title">تفاصيل التغييرات على ملفات المتقاعدين</h3>
                  <p>يعرض هذا السجل التعديلات المرتبطة بالموظفين الظاهرين في نتائج البحث فقط.</p>
                </div>
              </div>
              {retiredAuditEntries.length === 0 ? (
                <div className="retired-empty-state">
                  لا توجد تغييرات مسجلة لهذه الملفات. ستظهر تفاصيل الحقول قبل التعديل وبعده عند حفظ أي تعديل جديد.
                </div>
              ) : (
                <div className="retired-change-list">
                  {retiredAuditEntries.map((entry, index) => (
                    <article className="retired-change-card" key={`${entry.timestamp || "change"}-${entry.employeeId || entry.recordId}-${index}`}>
                      <header>
                        <div>
                          <strong>{entry.recordName || "موظف متقاعد"}</strong>
                          <span>رقم القيد: {entry.recordId || "—"}</span>
                        </div>
                        <div className="retired-change-meta">
                          <span className="retired-change-action">{entry.action || "تغيير"}</span>
                          <span>{entry.timestamp ? new Date(entry.timestamp).toLocaleString("ar-IQ") : "وقت غير محدد"}</span>
                          <span>بواسطة {entry.actor || "غير معروف"}</span>
                        </div>
                      </header>
                      {Array.isArray(entry.details) && entry.details.length > 0 ? (
                        <div className="retired-change-details">
                          {entry.details.map((detail, detailIndex) => (
                            <div className="retired-change-detail" key={`${detail.field}-${detailIndex}`}>
                              <strong>{detail.field}</strong>
                              <span>{detail.oldValue || "—"}</span>
                              <span aria-hidden="true">←</span>
                              <span>{detail.newValue || "—"}</span>
                            </div>
                          ))}
                        </div>
                      ) : (
                        <p className="retired-change-legacy">هذا التغيير محفوظ من إصدار سابق، ولم تُسجل تفاصيل الحقول القديمة والجديدة.</p>
                      )}
                    </article>
                  ))}
                </div>
              )}
            </section>
          </div>
        </section>
      )}

      {page==="employees" && showChart && <div className="analytics-panel">
        <header className="analytics-header">
          <h3>لوحة التحليلات والإحصائيات</h3>
          <button type="button" onClick={handleBackToTable}>رجوع للجدول</button>
        </header>
        <div className="analytics-content">
        <section className="analytics-under-30" aria-labelledby="analytics-under-30-title">
          <div className="analytics-under-30-header">
            <div>
              <h4 id="analytics-under-30-title">الموظفون الذين تقل أعمارهم عن 30 سنة</h4>
              <p>{analyticsDepartment ? `القسم: ${analyticsDepartment}` : 'جميع الأقسام'}</p>
            </div>
            <strong>{analyticsUnder30Employees.length} موظف</strong>
            <button type="button" onClick={() => {
              setShowChart(false)
              setShowUnder30Only(true)
              setShowRetiredOnly(false)
              setSearchTerm("")
              setDeptFilter(analyticsDepartment)
              setSectionFilter("")
              setUnitFilter("")
              setCurrentPage(0)
            }}>عرض سجلاتهم في الجدول</button>
          </div>
          <div className="analytics-under-30-table-wrapper">
            <table className="analytics-under-30-table">
              <thead>
                <tr><th>#</th><th>اسم الموظف</th><th>العمر</th><th>القسم</th></tr>
              </thead>
              <tbody>
                {analyticsUnder30Employees.length === 0 ? (
                  <tr><td colSpan="4" className="analytics-under-30-empty">لا توجد سجلات لأعمار أقل من 30 سنة ضمن الاختيار الحالي.</td></tr>
                ) : analyticsUnder30Employees.map(({details}, index) => (
                  <tr key={`${details.recordId}-${index}`}>
                    <td>{index + 1}</td>
                    <td>{details.name || "—"}</td>
                    <td>{details.age}</td>
                    <td>{details.dept || "غير محدد"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
        <div className="analytics-chart-grid">
          <div className="analytics-chart-card">
            <h4 style={{textAlign:'center'}}>توزيع الأعمار</h4>
            <p className="analytics-smart-chart-note">فئة 61+ تحصي فقط الموظفين الذين لديهم تمديد.</p>
            <ResponsiveContainer width="100%" height={440}>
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
          <div className="analytics-chart-card">
            <h4 style={{textAlign:'center'}}>توزيع الأقسام</h4>
            <ResponsiveContainer width="100%" height={440}>
              <PieChart>
                <Pie data={deptData} dataKey="count" nameKey="name" cx="50%" cy="46%" outerRadius={145}>
                  {deptData.map((entry, index) => <Cell key={`cell-${entry.name}-${index}`} fill={getDepartmentChartColor(index)} />)}
                </Pie>
                <Legend verticalAlign="bottom" />
                <Tooltip content={({active, payload}) => {
                  const entry = payload?.[0]?.payload
                  if (!active || !entry) return null
                  return (
                    <div className="analytics-pie-tooltip">
                      <strong>{entry.name}</strong>
                      <span>{entry.count} موظف</span>
                      <span>النسبة: {entry.percent}%</span>
                    </div>
                  )
                }} />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>
        <section className="analytics-smart-chart">
          <div className="analytics-smart-chart-header">
            <div>
              <h4>المخطط الذكي لإحصائيات القسم</h4>
              <p>اختر قسماً لعرض إحصائياته، أو اعرض بيانات جميع الأقسام.</p>
            </div>
            <label>
              القسم
              <select value={analyticsDepartment} onChange={event => setAnalyticsDepartment(event.target.value)}>
                <option value="">كل الأقسام</option>
                {deptData.map(({name}) => <option key={name} value={name}>{name}</option>)}
              </select>
            </label>
          </div>
          <div className="analytics-smart-stats">
            <strong>{analyticsDepartment || 'كل الأقسام'}: {analyticsTotal} موظف</strong>
            {analyticsSummary.map(({label, count}) => (
              <span key={label}>{label}: {count} ({analyticsTotal ? ((count / analyticsTotal) * 100).toFixed(1) : '0.0'}%)</span>
            ))}
          </div>
          <p className="analytics-smart-chart-note">نسبة الموظفين الحاصلين على تمديد تشمل كل من لديه تمديد، سواء كان بالعمل أو متقاعدًا.</p>
          <div className="analytics-smart-stats analytics-smart-highlights">
            {analyticsHighlights.map(({label, count}) => (
              <span key={label}>{label}: {count}</span>
            ))}
          </div>
          <ResponsiveContainer width="100%" height={320}>
            <BarChart data={analyticsChartData}>
              <CartesianGrid strokeDasharray="3 3" />
              <XAxis dataKey="name" />
              <YAxis allowDecimals={false} />
              <Tooltip formatter={(value, name, props) => [`${value} موظف (${props.payload.percent}%)`, name]} />
              <Bar dataKey="count" name="عدد الموظفين" radius={[6, 6, 0, 0]}>
                {analyticsChartData.map((entry, index) => <Cell key={entry.name} fill={['#1976D2', '#EF5350', '#9E9E9E'][index]} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </section>
        {analysisReport && <div style={{marginTop:20,background:'#E1BEE7',padding:15,borderRadius:8}}>
          <h4 style={{textAlign:'center'}}>تقرير التحليل الذكي - العدد الكلي: {analysisReport.total}</h4>
          <div className="analytics-chart-grid analytics-report-chart-grid">
            <div className="analytics-report-chart"><h4 style={{textAlign:'center'}}>ملخص التحليل الذكي</h4><ChartPie data={analysisReport.chartData} options={{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}}}} /></div>
            <div className="analytics-report-chart"><h4 style={{textAlign:'center'}}>نسبة الموظفين الحاصلين على تمديد</h4><ChartPie data={analysisReport.retirementStatusChartData} options={{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}}}} /></div>
            <div className="analytics-report-chart"><h4 style={{textAlign:'center'}}>تنبؤ أهلية التمديد خلال 6 أشهر</h4><ChartPie data={analysisReport.extensionEligibilityChartData} options={{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}}}} /></div>
          </div>
        </div>}
        <p style={{textAlign:'center',marginTop:20,fontSize:12,color:'#666'}}>{DESIGNER_SIGNATURE}</p>
        </div>
      </div>}

      <footer title="نظام إدارة المتقاعدين - البصرة" style={{textAlign:'center',marginTop:20,marginBottom:50,color:'#666',fontSize:12}}>
        {DESIGNER_SIGNATURE}
      </footer>

      <div className="ticker-bar" aria-label="تنبيه الموظفين الذين يقترب موعد تقاعدهم">
        <div className="ticker-track">
          <span>نظام إدارة المتقاعدين - تنبيه: الموظفون الذين سيتقاعدون خلال 3 أشهر يتم تمييزهم باللون البرتقالي | {DESIGNER_SIGNATURE}</span>
          <span aria-hidden="true">نظام إدارة المتقاعدين - تنبيه: الموظفون الذين سيتقاعدون خلال 3 أشهر يتم تمييزهم باللون البرتقالي | {DESIGNER_SIGNATURE}</span>
        </div>
      </div>
    </div>
  )
}

export default App
  