import React, { useEffect, useMemo, useState } from 'react'
import { Area, AreaChart, CartesianGrid, Legend, ResponsiveContainer, Tooltip as RTooltip, XAxis, YAxis, Line, LineChart, Bar, BarChart } from 'recharts'
import * as XLSX from 'xlsx'

const METER_TYPES = [
  { id: 'electricity', label: 'Electricity', defaultUnit: 'kWh' },
  { id: 'water', label: 'Water', defaultUnit: 'm³' },
  { id: 'gas', label: 'Gas', defaultUnit: 'Nm³' },
]

const LS_KEY = 'factory-utilities-dashboard-v1'

const uid = () => Math.random().toString(36).slice(2,9)
const fmtDateKey = d => {
  const dt = new Date(d)
  const y = dt.getFullYear()
  const m = String(dt.getMonth()+1).padStart(2,'0')
  const day = String(dt.getDate()).padStart(2,'0')
  return `${y}-${m}-${day}`
}

function calcUsage(readings){
  const out = []
  for(let i=0;i<readings.length;i++){
    const prev = i>0? readings[i-1]: null
    const curr = readings[i]
    const usage = prev? Math.max(0, curr.value - prev.value): 0
    out.push({ ...curr, usage })
  }
  return out
}

function summarizeUsage(readings){
  const sum = readings.reduce((a,r)=>a+(r.usage||0),0)
  const n = readings.length
  const avg = n? sum / n : 0
  const today = readings.at(-1)?.usage || 0
  const prev = readings.length>1? readings.at(-2).usage : 0
  const dod = prev? ((today - prev)/prev)*100 : 0
  return { sum, avg, today, dod }
}

export default function App(){
  const [state, setState] = useState(()=>{
    try{
      const raw = localStorage.getItem(LS_KEY)
      if(raw) return JSON.parse(raw)
    }catch(e){}
    return {
      preferredTime: '06:00',
      meters: [
        { id: uid(), name: 'Main Power', type: 'electricity', unit: 'kWh', active: true },
        { id: uid(), name: 'City Water', type: 'water', unit: 'm³', active: true },
        { id: uid(), name: 'Boiler Gas', type: 'gas', unit: 'Nm³', active: true },
      ],
      readings: []
    }
  })

  useEffect(()=>{
    localStorage.setItem(LS_KEY, JSON.stringify(state))
  },[state])

  const metersById = useMemo(()=>Object.fromEntries(state.meters.map(m=>[m.id,m])),[state.meters])

  const seriesByMeter = useMemo(()=>{
    const by = {}
    for(const r of state.readings){
      if(!by[r.meterId]) by[r.meterId] = []
      by[r.meterId].push(r)
    }
    for(const k of Object.keys(by)){
      by[k].sort((a,b)=> new Date(a.date)-new Date(b.date))
    }
    return by
  },[state.readings])

  const enrichedByMeter = useMemo(()=>{
    const out = {}
    for(const [id, arr] of Object.entries(seriesByMeter)){
      out[id] = calcUsage(arr)
    }
    return out
  },[seriesByMeter])

  const totalsByDate = useMemo(()=>{
    const map = {}
    for(const [mid, arr] of Object.entries(enrichedByMeter)){
      const meter = metersById[mid]
      if(!meter || !meter.active) continue
      for(const r of arr){
        const key = fmtDateKey(r.date)
        map[key] = map[key] || { date:key, usage:0 }
        map[key].usage += r.usage || 0
      }
    }
    return Object.values(map).sort((a,b)=> new Date(a.date)-new Date(b.date))
  },[enrichedByMeter, metersById])

  const totalsSummary = useMemo(()=> summarizeUsage(totalsByDate), [totalsByDate])

  const [form, setForm] = useState({})

  function addReading(){
    const meterId = form.meterId
    const dateKey = form.date || fmtDateKey(new Date())
    const time = form.time || state.preferredTime || '06:00'
    const value = Number(form.value)
    const note = form.note || ''
    if(!meterId || !dateKey || !Number.isFinite(value)){
      alert('Meter, Date, and numeric Value are required.')
      return
    }
    const date = new Date(`${dateKey} ${time}`)
    setState(s => ({ ...s, readings: [...s.readings, { id: uid(), meterId, date: date.toISOString(), value, note }] }))
    setForm({})
  }

  function removeReading(id){
    if(!confirm('Delete this entry?')) return
    setState(s=> ({ ...s, readings: s.readings.filter(r=> r.id !== id) }))
  }

  function addMeter(){
    setState(s => ({ ...s, meters:[...s.meters, { id: uid(), name:'New Meter', type:'electricity', unit:'kWh', active:true }]}))
  }

  function removeMeter(id){
    if(!confirm('Delete this meter and its readings?')) return
    setState(s => ({ ...s,
      meters: s.meters.filter(m=>m.id!==id),
      readings: s.readings.filter(r=>r.meterId!==id)
    }))
  }

  function updateMeter(id, patch){
    setState(s => ({ ...s, meters: s.meters.map(m => m.id===id ? { ...m, ...patch } : m ) }))
  }

  function exportToExcel(){
    const rows = state.readings.map(r=>{
      const m = metersById[r.meterId] || {}
      return {
        Date: fmtDateKey(r.date),
        Time: new Date(r.date).toTimeString().slice(0,8),
        Meter: m.name || r.meterId,
        Type: m.type || '',
        Unit: m.unit || '',
        Value: r.value,
        Note: r.note || ''
      }
    })
    const ws = XLSX.utils.json_to_sheet(rows)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Readings')
    const wbout = XLSX.write(wb, { bookType:'xlsx', type:'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `Utilities_Readings_${Date.now()}.xlsx`
    a.click()
    URL.revokeObjectURL(url)
  }

  function exportTemplate(){
    const rows = [
      { Date:'2025-08-09', Time:'06:00:00', Meter:'Main Power', Type:'electricity', Unit:'kWh', Value:12345, Note:'example' },
      { Date:'2025-08-09', Time:'06:00:00', Meter:'City Water', Type:'water', Unit:'m³', Value:987, Note:'example' }
    ]
    const ws = XLSX.utils.json_to_sheet(rows)
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, 'Template')
    const wbout = XLSX.write(wb, { bookType:'xlsx', type:'array' })
    const blob = new Blob([wbout], { type: 'application/octet-stream' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = `Utilities_Template.xlsx`
    a.click()
    URL.revokeObjectURL(url)
  }

  function importExcel(file){
    const reader = new FileReader()
    reader.onload = e => {
      try{
        const data = new Uint8Array(e.target.result)
        const wb = XLSX.read(data, { type:'array' })
        const sheet = wb.Sheets[wb.SheetNames[0]]
        const json = XLSX.utils.sheet_to_json(sheet, { defval:'' })

        const currentByName = Object.fromEntries(state.meters.map(m=>[m.name,m]))
        const newMeters = []
        const newReadings = []

        for(const row of json){
          const name = String(row.Meter||'').trim()
          if(!name) continue
          let meterId = currentByName[name]?.id
          if(!meterId){
            const t = String(row.Type||'electricity').toLowerCase()
            const unit = row.Unit? String(row.Unit) : (METER_TYPES.find(mt=>mt.id===t)?.defaultUnit || '')
            const m = { id: uid(), name, type: t, unit, active:true }
            newMeters.push(m)
            meterId = m.id
          }
          const dateStr = `${row.Date||''} ${row.Time||'06:00:00'}`.trim()
          const value = Number(row.Value)
          if(!Number.isFinite(value)) continue
          newReadings.push({ id: uid(), meterId, date: new Date(dateStr).toISOString(), value, note: String(row.Note||'') })
        }

        setState(s => ({ ...s, meters:[...s.meters, ...newMeters], readings:[...s.readings, ...newReadings] }))
        alert('Import complete')
      }catch(err){
        console.error(err)
        alert('Import failed. Check file format.')
      }
    }
    reader.readAsArrayBuffer(file)
  }

  return (
    <div className="container">
      <div className="header">
        <div>
          <h1 className="h1">Factory Utilities Dashboard</h1>
          <div className="muted">Daily readings at {state.preferredTime} · Track Electricity / Water / Gas</div>
        </div>
        <div className="toolbar">
          <button className="btn secondary" onClick={exportTemplate}>📄 Template</button>
          <label className="btn secondary">
            📤 Import
            <input type="file" accept=".xlsx,.xls,.csv" style={{display:'none'}}
              onChange={(e)=> e.target.files?.[0] && importExcel(e.target.files[0]) } />
          </label>
          <button className="btn" onClick={exportToExcel}>⬇️ Export</button>
        </div>
      </div>

      <div className="row">
        <div className="card">
          <h3>Today</h3>
          <div className="content">
            <div className="kpi">
              <div>
                <div className="label">Total Usage</div>
                <div className="value">{totalsSummary.today.toFixed(2)}</div>
              </div>
              <div>
                <div className="label">DoD Change</div>
                <div className="value" style={{color: totalsSummary.dod>=0? 'var(--warn)':'var(--ok)'}}>
                  {Number.isFinite(totalsSummary.dod)? `${totalsSummary.dod.toFixed(1)}%`:'-'}
                </div>
              </div>
              <div>
                <div className="label">Avg</div>
                <div className="value">{totalsSummary.avg.toFixed(2)}</div>
              </div>
              <div>
                <div className="label">Sum</div>
                <div className="value">{totalsSummary.sum.toFixed(2)}</div>
              </div>
            </div>
          </div>
        </div>

        <div className="card" style={{gridColumn:'span 2'}}>
          <h3>Total Usage Trend</h3>
          <div className="content" style={{height:280}}>
            <ResponsiveContainer width="100%" height="100%">
              <AreaChart data={totalsByDate} margin={{ top: 10, right: 20, left: 0, bottom: 0 }}>
                <defs>
                  <linearGradient id="g1" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#2563eb" stopOpacity={0.35}/>
                    <stop offset="95%" stopColor="#2563eb" stopOpacity={0}/>
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="date" />
                <YAxis />
                <RTooltip />
                <Legend />
                <Area type="monotone" dataKey="usage" name="Total" stroke="#2563eb" fillOpacity={1} fill="url(#g1)" />
              </AreaChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      <div className="grid" style={{marginTop:16}}>
        <div className="card">
          <h3>Add Reading</h3>
          <div className="content grid">
            <div>
              <div className="label">Meter</div>
              <select value={form.meterId||''} onChange={e=> setForm(f=>({...f, meterId:e.target.value}))}>
                <option value="" disabled>Select meter</option>
                {state.meters.map(m => (
                  <option key={m.id} value={m.id}>{m.name} · {METER_TYPES.find(t=>t.id===m.type)?.label} ({m.unit})</option>
                ))}
              </select>
            </div>
            <div className="grid cols-2">
              <div>
                <div className="label">Date</div>
                <input className="input" type="date" value={form.date||fmtDateKey(new Date())} onChange={e=> setForm(f=>({...f, date:e.target.value}))} />
              </div>
              <div>
                <div className="label">Time</div>
                <input className="input" type="time" value={form.time||state.preferredTime||'06:00'} onChange={e=> setForm(f=>({...f, time:e.target.value}))} />
              </div>
            </div>
            <div>
              <div className="label">Reading Value</div>
              <input className="input" placeholder="e.g., 12345" value={form.value||''} onChange={e=> setForm(f=>({...f, value:e.target.value}))} />
            </div>
            <div>
              <div className="label">Note</div>
              <input className="input" placeholder="optional" value={form.note||''} onChange={e=> setForm(f=>({...f, note:e.target.value}))} />
            </div>
            <div>
              <button className="btn" onClick={addReading}>➕ Add</button>
            </div>
          </div>
        </div>

        <div className="card">
          <h3>Meters</h3>
          <div className="content grid">
            {state.meters.map(m => (
              <div key={m.id} className="card" style={{borderRadius:10}}>
                <div className="content grid">
                  <div className="badge">ID: {m.id}</div>
                  <div>
                    <div className="label">Name</div>
                    <input className="input" value={m.name} onChange={e=> updateMeter(m.id, { name:e.target.value })} />
                  </div>
                  <div className="grid cols-2">
                    <div>
                      <div className="label">Type</div>
                      <select value={m.type} onChange={e=> updateMeter(m.id, { type: e.target.value })}>
                        {METER_TYPES.map(t => <option key={t.id} value={t.id}>{t.label}</option>)}
                      </select>
                    </div>
                    <div>
                      <div className="label">Unit</div>
                      <input className="input" value={m.unit} onChange={e=> updateMeter(m.id, { unit:e.target.value })} />
                    </div>
                  </div>
                  <div style={{display:'flex',gap:8,alignItems:'center'}}>
                    <label><input type="checkbox" checked={!!m.active} onChange={e=> updateMeter(m.id, { active: e.target.checked })} /> Active</label>
                    <button className="btn secondary" onClick={()=> removeMeter(m.id)}>🗑️ Delete</button>
                  </div>
                </div>
              </div>
            ))}
            <button className="btn" onClick={addMeter}>➕ Add Meter</button>
          </div>
        </div>
      </div>

      <div className="card" style={{marginTop:16}}>
        <h3>Recent Entries</h3>
        <div className="content" style={{overflowX:'auto'}}>
          <table className="table">
            <thead>
              <tr>
                <th>Date</th>
                <th>Meter</th>
                <th>Value</th>
                <th>Usage</th>
                <th>Unit</th>
                <th>Note</th>
                <th>Actions</th>
              </tr>
            </thead>
            <tbody>
              {[...state.readings]
                .sort((a,b)=> new Date(b.date)-new Date(a.date))
                .slice(0,100)
                .map(r => {
                  const m = metersById[r.meterId]
                  const arr = enrichedByMeter[r.meterId] || []
                  const idx = arr.findIndex(x=> x.id===r.id)
                  const usage = idx>=0 ? arr[idx].usage : 0
                  return (
                    <tr key={r.id}>
                      <td>{new Date(r.date).toLocaleString()}</td>
                      <td>{m?.name || r.meterId}</td>
                      <td>{r.value}</td>
                      <td>{usage.toFixed(2)}</td>
                      <td>{m?.unit || ''}</td>
                      <td>{r.note}</td>
                      <td><button className="btn secondary" onClick={()=> removeReading(r.id)}>🗑️</button></td>
                    </tr>
                  )
                })
              }
            </tbody>
          </table>
        </div>
      </div>

      <div className="card" style={{marginTop:16}}>
        <h3>Charts by Meter</h3>
        <div className="content grid cols-2">
          {state.meters.filter(m=>m.active).map(m => {
            const data = (enrichedByMeter[m.id]||[]).map(r => ({
              date: fmtDateKey(r.date),
              usage: r.usage,
              value: r.value
            }))
            return (
              <div key={m.id} className="card">
                <h3 style={{borderBottom:'1px solid #e5e7eb', padding:'8px 12px'}}>{m.name} · {METER_TYPES.find(t=>t.id===m.type)?.label} ({m.unit})</h3>
                <div className="content" style={{height:260}}>
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={data} margin={{ top:10, right:20, left:0, bottom:0 }}>
                      <CartesianGrid strokeDasharray="3 3" />
                      <XAxis dataKey="date" />
                      <YAxis />
                      <RTooltip />
                      <Legend />
                      <Line type="monotone" dataKey="usage" name="Daily Usage" stroke="#10b981" dot={false} />
                      <Line type="monotone" dataKey="value" name="Reading" stroke="#6366f1" dot={false} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
              </div>
            )
          })}
        </div>
      </div>

      <div className="footer">
        Tip: Import Excel with columns <b>Date, Time, Meter, Type, Unit, Value, Note</b>. Data is stored in your browser. Export regularly for backup.
      </div>
    </div>
  )
}
