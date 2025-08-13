import React, { useMemo, useState } from 'react'
import { motion } from 'framer-motion'
import { Download, RefreshCcw, CheckCircle2, Globe } from 'lucide-react'
import * as XLSX from 'xlsx'
import { Card, CardContent, CardHeader, CardTitle } from './components/ui/card.jsx'
import { Button } from './components/ui/button.jsx'
import { Input } from './components/ui/input.jsx'
import { Select, SelectItem } from './components/ui/select.jsx'

const i18n = {
  vi: { appTitle:'Đánh giá năng lực tìm việc (NKT)', info:'1) Thông tin người được đánh giá',
    name:'Họ tên', phone:'Số điện thoại', evaluator:'Người đánh giá', date:'Ngày đánh giá',
    scoring:'2) Chấm điểm theo tiêu chí', result:'3) Kết quả', total:'Tổng điểm', classify:'Phân loại',
    btnExcel:'Tải Excel', btnReset:'Làm mới điểm', placeholderName:'Nguyễn Văn A', placeholderPhone:'090...',
    placeholderEvaluator:'NV CTXH / Tư vấn viên', notePlaceholder:'Ghi chú (tùy chọn)',
    mobileHint:'Ứng dụng chạy trên trình duyệt, thân thiện di động. Dữ liệu chỉ lưu trên thiết bị cho đến khi bạn tải Excel.',
    sections:[
      {title:'1. Kiến thức & kỹ năng tìm việc (20đ)', items:['Hiểu biết thị trường lao động','Kỹ năng sử dụng công cụ tìm việc','Kỹ năng viết hồ sơ & CV','Kỹ năng ứng tuyển & phỏng vấn']},
      {title:'2. Năng lực nghề nghiệp & chuyên môn (25đ)', items:['Trình độ chuyên môn/kỹ thuật','Kỹ năng thực hành nghề','Khả năng dùng công nghệ hỗ trợ','Kỹ năng mềm','Khả năng học hỏi & thích ứng']},
      {title:'3. Tự quản & thái độ (20đ)', items:['Tự tin & động lực tìm việc','Quản lý thời gian & kế hoạch','Kỷ luật & trách nhiệm','Thái độ tích cực']},
      {title:'4. Sức khỏe & khả năng làm việc (15đ)', items:['Sức khỏe phù hợp','Khả năng di chuyển / tiếp cận','Sẵn sàng về môi trường hỗ trợ']},
      {title:'5. Mạng lưới hỗ trợ (20đ)', items:['Quan hệ cá nhân & gia đình hỗ trợ','Liên kết với tổ chức hỗ trợ NKT','Khả năng tận dụng ưu đãi tuyển dụng','Tiếp cận thông tin tuyển dụng']},
    ],
    exportTitle:'BẢNG ĐÁNH GIÁ NĂNG LỰC TÌM KIẾM VIỆC LÀM CHO NKT', sheetName:'Danh_gia',
    tableHeader:['Nhóm tiêu chí','Tiêu chí','Điểm (1-5)','Ghi chú'], classes:[[80,'Năng lực cao – Tự tìm và giữ việc'],[60,'Năng lực khá – Cần hỗ trợ một số khâu'],[40,'Năng lực trung bình – Cần hỗ trợ toàn diện'],[0,'Năng lực thấp – Cần hỗ trợ chuyên sâu']],
    lang:'Ngôn ngữ'},
  en: { appTitle:'Job Search Ability Assessment (PWD)', info:'1) Assessee Information',
    name:'Full name', phone:'Phone number', evaluator:'Assessor', date:'Assessment date',
    scoring:'2) Score by criteria', result:'3) Result', total:'Total score', classify:'Classification',
    btnExcel:'Export Excel', btnReset:'Reset scores', placeholderName:'John Doe', placeholderPhone:'090...',
    placeholderEvaluator:'Social worker / Counselor', notePlaceholder:'Notes (optional)',
    mobileHint:'Mobile-friendly web app. Data stays on device until you export to Excel.',
    sections:[
      {title:'1. Job search knowledge & skills (20)', items:['Labour market understanding','Using job search tools','Resume/CV writing skills','Application & interview skills']},
      {title:'2. Occupational capability & expertise (25)', items:['Professional/technical level','Hands-on job skills','Assistive tech use capability','Soft skills','Learning & adaptability']},
      {title:'3. Self-management & attitude (20)', items:['Confidence & motivation','Time management & planning','Discipline & responsibility','Positive attitude']},
      {title:'4. Health & work capacity (15)', items:['Appropriate health status','Mobility / accessibility','Workplace support readiness']},
      {title:'5. Support network (20)', items:['Family/personal support','Links to disability support orgs','Use of hiring incentives','Access to job information']},
    ],
    exportTitle:'JOB SEARCH ABILITY ASSESSMENT (PWD)', sheetName:'Assessment',
    tableHeader:['Section','Criterion','Score (1-5)','Notes'], classes:[[80,'High ability – Can find & retain work'],[60,'Good – Needs some support'],[40,'Average – Needs comprehensive support'],[0,'Low – Needs intensive support']],
    lang:'Language'}
}

export default function App(){
  const [lang,setLang]=useState('vi')
  const t=i18n[lang]
  const sections=t.sections
  const [info,setInfo]=useState({name:'',phone:'',evaluator:'',date:new Date().toISOString().slice(0,10)})
  const makeKey=(title,item)=>`${title}__${item}`
  const [scores,setScores]=useState({})
  const [notes,setNotes]=useState({})
  const total=useMemo(()=>Object.values(scores).reduce((a,v)=>a+(parseInt(v)||0),0),[scores])
  const classify=(sum)=>{
    for(const [min,label] of t.classes){ if(sum>=min) return label }
    return t.classes[t.classes.length-1][1]
  }
  const classification=useMemo(()=>classify(total),[total,lang])

  function exportExcel(){
    const rows=[]
    rows.push([t.exportTitle]); rows.push([])
    rows.push([t.name,info.name,t.phone,info.phone,t.evaluator,info.evaluator,t.date,info.date])
    rows.push([]); rows.push(t.tableHeader)
    sections.forEach((sec)=>{
      sec.items.forEach((it,idx)=>{
        const k=makeKey(sec.title,it)
        rows.push([idx===0?sec.title:'',it,scores[k]||'',notes[k]||''])
      })
    })
    rows.push([]); rows.push([t.total,total,t.classify,classification])
    const wb=XLSX.utils.book_new(); const ws=XLSX.utils.aoa_to_sheet(rows)
    XLSX.utils.book_append_sheet(wb,ws,t.sheetName)
    const filename= lang==='vi'?`Danh_gia_tim_viec_NKT_${info.name||'khach'}.xlsx`:`Job_Search_Ability_${info.name||'guest'}.xlsx`
    XLSX.writeFile(wb,filename)
  }

  return (<div className="min-h-screen bg-gray-50">
    <header className="sticky top-0 z-10 bg-white border-b">
      <div className="max-w-4xl mx-auto px-4 py-3 flex items-center justify-between gap-3">
        <div className="font-semibold text-lg">{t.appTitle}</div>
        <div className="flex items-center gap-2 text-sm">
          <Globe className="w-4 h-4" />
          <select className="select" value={lang} onChange={(e)=>setLang(e.target.value)}>
            <option value="vi">Tiếng Việt</option>
            <option value="en">English</option>
          </select>
        </div>
      </div>
    </header>

    <main className="max-w-4xl mx-auto p-4 space-y-6">
      <Card>
        <CardHeader><CardTitle>{t.info}</CardTitle></CardHeader>
        <CardContent className="grid grid-cols-1 md:grid-cols-2 gap-4">
          <div><div className="text-sm text-gray-600 mb-1">{t.name}</div>
            <Input value={info.name} onChange={(e)=>setInfo({...info,name:e.target.value})} placeholder={t.placeholderName}/></div>
          <div><div className="text-sm text-gray-600 mb-1">{t.phone}</div>
            <Input value={info.phone} onChange={(e)=>setInfo({...info,phone:e.target.value})} placeholder={t.placeholderPhone}/></div>
          <div><div className="text-sm text-gray-600 mb-1">{t.evaluator}</div>
            <Input value={info.evaluator} onChange={(e)=>setInfo({...info,evaluator:e.target.value})} placeholder={t.placeholderEvaluator}/></div>
          <div><div className="text-sm text-gray-600 mb-1">{t.date}</div>
            <Input type="date" value={info.date} onChange={(e)=>setInfo({...info,date:e.target.value})}/></div>
        </CardContent>
      </Card>

      <Card>
        <CardHeader><CardTitle>{t.scoring}</CardTitle></CardHeader>
        <CardContent className="space-y-6">
          {sections.map((sec)=>(
            <section key={sec.title} className="bg-white rounded-2xl border p-3 md:p-4">
              <h3 className="font-semibold mb-3">{sec.title}</h3>
              <div className="space-y-3">
                {sec.items.map((it)=>{
                  const k=makeKey(sec.title,it)
                  return (<div key={k} className="grid grid-cols-1 md:grid-cols-12 gap-3 items-center">
                    <div className="md:col-span-6 lg:col-span-7 text-sm">{it}</div>
                    <div className="md:col-span-3 lg:col-span-2">
                      <select className="select" value={scores[k]||''} onChange={(e)=>setScores((p)=>({...p,[k]:e.target.value}))}>
                        <option value=""></option>
                        <option value="1">1</option>
                        <option value="2">2</option>
                        <option value="3">3</option>
                        <option value="4">4</option>
                        <option value="5">5</option>
                      </select>
                    </div>
                    <div className="md:col-span-3 lg:col-span-3">
                      <Input placeholder={t.notePlaceholder} value={notes[k]||''} onChange={(e)=>setNotes((p)=>({...p,[k]:e.target.value}))}/>
                    </div>
                  </div>)
                })}
              </div>
            </section>
          ))}
        </CardContent>
      </Card>

      <Card>
        <CardHeader><CardTitle>{t.result}</CardTitle></CardHeader>
        <CardContent>
          <div className="grid grid-cols-1 md:grid-cols-3 gap-4 items-center">
            <motion.div initial={{opacity:0,y:8}} animate={{opacity:1,y:0}} className="p-4 rounded-2xl bg-gray-100 border">
              <div className="text-sm text-gray-600">{t.total}</div>
              <div className="text-3xl font-bold">{total}</div>
            </motion.div>
            <motion.div initial={{opacity:0,y:8}} animate={{opacity:1,y:0}} className="p-4 rounded-2xl border"
              style={{ backgroundColor: total>=80?'#ecfeff': total>=60?'#f0fdf4': total>=40?'#fff7ed':'#fef2f2' }}>
              <div className="text-sm text-gray-600">{t.classify}</div>
              <div className="text-lg font-semibold inline-flex items-center gap-2">
                <CheckCircle2 className="w-5 h-5"/>{classicationFix()}
              </div>
            </motion.div>
          </div>

          <div className="mt-4 flex flex-wrap gap-3">
            <Button onClick={exportExcel} className="flex items-center gap-2"><Download className="w-4 h-4"/>{t.btnExcel}</Button>
            <Button variant="secondary" onClick={()=>{ setScores({}); setNotes({}); }} className="flex items-center gap-2">
              <RefreshCcw className="w-4 h-4"/>{t.btnReset}
            </Button>
          </div>

          <p className="text-xs text-gray-500 mt-3">{t.mobileHint}</p>
        </CardContent>
      </Card>
    </main>
  </div>)

  function classicationFix(){ return classification }
}
