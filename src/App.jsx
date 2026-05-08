import React, { useState, useEffect } from 'react';
import { initializeApp } from 'firebase/app';
import { 
  getFirestore, 
  collection, 
  doc, 
  addDoc, 
  updateDoc, 
  deleteDoc, 
  onSnapshot, 
  query 
} from 'firebase/firestore';
import { 
  getAuth, 
  signInAnonymously, 
  signInWithCustomToken, 
  onAuthStateChanged 
} from 'firebase/auth';
import { 
  Plus, 
  Trash2, 
  Edit2, 
  Save, 
  X, 
  Search, 
  GraduationCap, 
  LayoutDashboard,
  Users,
  User,
  CheckCircle2,
  AlertTriangle,
  BookOpen,
  Calendar,
  Award,
  BookCheck,
  Star,
  ArrowLeft,
  FileSpreadsheet,
  Printer,
  Trophy,
  FileText
} from 'lucide-react';

const firebaseConfig = {
  apiKey: "AIzaSyD06SMCd6LZlhH2YtffCHDXsqlPBnTQIyQ",
  authDomain: "e-nilai-9750b.firebaseapp.com",
  projectId: "e-nilai-9750b",
  storageBucket: "e-nilai-9750b.firebasestorage.app",
  messagingSenderId: "519436447003",
  appId: "1:519436447003:web:9974b87a14f8161189b7be"
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

const appId = "app-nilai-dashboard";// Helper to Load External Libraries via Script Tags
const loadScripts = () => {
  return new Promise((resolve) => {
    if (window.XLSX && window.jspdf) {
      resolve();
      return;
    }

    const xlsxScript = document.createElement('script');
    xlsxScript.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
    
    const jspdfScript = document.createElement('script');
    jspdfScript.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js';

    const jspdfTableScript = document.createElement('script');
    jspdfTableScript.src = 'https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.5.28/jspdf.plugin.autotable.min.js';

    document.head.appendChild(xlsxScript);
    
    xlsxScript.onload = () => {
      document.head.appendChild(jspdfScript);
      jspdfScript.onload = () => {
        document.head.appendChild(jspdfTableScript);
        jspdfTableScript.onload = () => resolve();
      };
    };
  });
};

const App = () => {
  const [user, setUser] = useState(null);
  const [loading, setLoading] = useState(true);
  const [students, setStudents] = useState([]);
  const [searchTerm, setSearchTerm] = useState('');
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [activeTab, setActiveTab] = useState('dashboard');
  const [editingId, setEditingId] = useState(null);
  
  const [selectedSemester, setSelectedSemester] = useState(null);
  const [tempNilai, setTempNilai] = useState({});
  
  const [toast, setToast] = useState({ show: false, message: '', type: 'success' });
  const [deleteConfirm, setDeleteConfirm] = useState({ show: false, id: null, name: '' });
  
  const mapelList = [
    { key: "agama", label: "Agama" },
    { key: "pancasila", label: "Pancasila" },
    { key: "indo", label: "B. Indo" },
    { key: "mtk", label: "MTK" },
    { key: "ipas", label: "IPAS" },
    { key: "inggris", label: "B. Inggris" },
    { key: "pjok", label: "PJOK" },
    { key: "seni", label: "Seni" }
  ];

  const mapelFullNames = {
    "agama": "Pendidikan Agama dan Budi Pekerti",
    "pancasila": "Pendidikan Pancasila",
    "indo": "Bahasa Indonesia",
    "mtk": "Matematika",
    "ipas": "Ilmu Pengetahuan Alam dan Sosial (IPAS)",
    "inggris": "Bahasa Inggris",
    "pjok": "Pendidikan Jasmani, Olahraga, dan Kesehatan (PJOK)",
    "seni": "Seni dan Budaya"
  };

  const [formData, setFormData] = useState({
    nama: '', nisn: '', gender: 'Laki-laki',
    nilai: { k4s1: {}, k4s2: {}, k5s1: {}, k5s2: {}, k6s1: {}, us: {} }
  });

  useEffect(() => {
    const initApp = async () => {
      await loadScripts();
      try {
        if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch (err) { console.error(err); }
    };
    initApp();
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      setUser(u);
      setLoading(false);
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (!user) return;
    const q = collection(db, 'artifacts', appId, 'public', 'data', 'students_v3');
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const data = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      setStudents(data);
      
      const initialTemp = {};
      data.forEach(s => {
        initialTemp[s.id] = s.nilai?.[selectedSemester] || {};
      });
      setTempNilai(initialTemp);
    }, (error) => console.error(error));
    return () => unsubscribe();
  }, [user, selectedSemester]);

  const showToast = (message, type = 'success') => {
    setToast({ show: true, message, type });
    setTimeout(() => setToast({ show: false, message: '', type: 'success' }), 3000);
  };

  const calculateMapelData = (student, mapelKey) => {
    const fullName = mapelFullNames[mapelKey];
    const n = student.nilai || {};
    
    const s1 = parseFloat(n.k4s1?.[fullName]) || 0;
    const s2 = parseFloat(n.k4s2?.[fullName]) || 0;
    const s3 = parseFloat(n.k5s1?.[fullName]) || 0;
    const s4 = parseFloat(n.k5s2?.[fullName]) || 0;
    const s5 = parseFloat(n.k6s1?.[fullName]) || 0;
    const us = parseFloat(n.us?.[fullName]) || 0;

    const avgSemester = (s1 + s2 + s3 + s4 + s5) / 5;
    const na = (avgSemester * 0.7) + (us * 0.3);

    return { s1, s2, s3, s4, s5, us, avgSemester, na };
  };

  const getLeggerWithRankings = () => {
    const studentsWithAvg = students.map(s => {
      let totalNA = 0;
      mapelList.forEach(m => {
        const stats = calculateMapelData(s, m.key);
        totalNA += stats.na;
      });
      const finalAvgNA = totalNA / mapelList.length;
      return { ...s, finalAvgNA };
    });

    const ranked = [...studentsWithAvg].sort((a, b) => b.finalAvgNA - a.finalAvgNA);
    
    return studentsWithAvg.map(s => {
      const rank = ranked.findIndex(r => r.id === s.id) + 1;
      return { ...s, rank };
    });
  };

  const exportToExcel = () => {
    if (!window.XLSX) return showToast("Pustaka Excel belum siap.", "error");
    
    const dataWithRank = getLeggerWithRankings().sort((a, b) => (a.nama || '').localeCompare(b.nama || ''));
    const worksheetData = dataWithRank.map((s, index) => {
      const row = {
        "No": index + 1,
        "Nama": s.nama,
        "NISN": s.nisn,
        "JK": s.gender === 'Laki-laki' ? 'L' : 'P'
      };
      mapelList.forEach(m => {
        const stats = calculateMapelData(s, m.key);
        row[`${m.label} (NA)`] = stats.na.toFixed(2);
      });
      row["Rata-rata NA"] = s.finalAvgNA.toFixed(2);
      row["Peringkat"] = s.rank;
      return row;
    });

    const ws = window.XLSX.utils.json_to_sheet(worksheetData);
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "Legger Nilai");
    window.XLSX.writeFile(wb, "Legger_Nilai_Siswa.xlsx");
    showToast("Excel berhasil diunduh");
  };

  const exportToPDF = () => {
    if (!window.jspdf) return showToast("Pustaka PDF belum siap.", "error");
    
    const { jsPDF } = window.jspdf;
    const doc = new jsPDF('l', 'mm', 'a4');
    const dataWithRank = getLeggerWithRankings().sort((a, b) => (a.nama || '').localeCompare(b.nama || ''));
    
    doc.setFontSize(16);
    doc.text("LEGGER NILAI REKAPITULASI - SDN DIGITAL UTAMA", 14, 15);
    doc.setFontSize(10);
    doc.text(`Dicetak pada: ${new Date().toLocaleDateString('id-ID')}`, 14, 22);

    const headers = [["No", "Nama Siswa", "NISN", "JK", ...mapelList.map(m => m.label), "Rata-rata", "Rank"]];
    const rows = dataWithRank.map((s, index) => [
      index + 1,
      s.nama,
      s.nisn,
      s.gender === 'Laki-laki' ? 'L' : 'P',
      ...mapelList.map(m => calculateMapelData(s, m.key).na.toFixed(2)),
      s.finalAvgNA.toFixed(2),
      s.rank
    ]);

    doc.autoTable({
      head: headers,
      body: rows,
      startY: 30,
      theme: 'grid',
      headStyles: { fillColor: [79, 70, 229], fontSize: 8 },
      styles: { fontSize: 7 }
    });

    doc.save("Legger_Nilai_Siswa.pdf");
    showToast("PDF berhasil diunduh");
  };

  const handleSubmitSiswa = async (e) => {
    if (e) e.preventDefault();
    const payload = {
      nama: formData.nama,
      nisn: formData.nisn,
      gender: formData.gender,
      nilai: formData.nilai || { k4s1: {}, k4s2: {}, k5s1: {}, k5s2: {}, k6s1: {}, us: {} },
      updatedAt: new Date().toISOString()
    };
    try {
      if (editingId) {
        await updateDoc(doc(db, 'artifacts', appId, 'public', 'data', 'students_v3', editingId), payload);
        showToast("Data siswa diperbarui!");
      } else {
        await addDoc(collection(db, 'artifacts', appId, 'public', 'data', 'students_v3'), payload);
        showToast("Siswa baru ditambahkan!");
      }
      resetForm();
    } catch (err) { showToast("Gagal menyimpan.", "error"); }
  };

  const handleSaveNilaiSiswa = async (studentId) => {
    const currentNilai = tempNilai[studentId] || {};
    const student = students.find(s => s.id === studentId);
    if (!student) return;

    try {
      const updatedAllNilai = { ...student.nilai, [selectedSemester]: currentNilai };
      await updateDoc(doc(db, 'artifacts', appId, 'public', 'data', 'students_v3', studentId), {
        nilai: updatedAllNilai,
        updatedAt: new Date().toISOString()
      });
      showToast(`Nilai ${student.nama} disimpan`);
    } catch (err) { showToast("Gagal menyimpan.", "error"); }
  };

  const handleTempNilaiChange = (studentId, mapelKey, value) => {
    setTempNilai(prev => ({
      ...prev,
      [studentId]: {
        ...(prev[studentId] || {}),
        [mapelFullNames[mapelKey]]: value
      }
    }));
  };

  const resetForm = () => {
    setFormData({
      nama: '', nisn: '', gender: 'Laki-laki',
      nilai: { k4s1: {}, k4s2: {}, k5s1: {}, k5s2: {}, k6s1: {}, us: {} }
    });
    setEditingId(null);
    setIsModalOpen(false);
  };

  const menuSemesters = [
    { id: 'k4s1', title: 'Kelas 4', sub: 'Semester 1', icon: <Calendar />, color: 'indigo' },
    { id: 'k4s2', title: 'Kelas 4', sub: 'Semester 2', icon: <Calendar />, color: 'indigo' },
    { id: 'k5s1', title: 'Kelas 5', sub: 'Semester 1', icon: <BookCheck />, color: 'blue' },
    { id: 'k5s2', title: 'Kelas 5', sub: 'Semester 2', icon: <BookCheck />, color: 'blue' },
    { id: 'k6s1', title: 'Kelas 6', sub: 'Semester 1', icon: <Star />, color: 'amber' },
    { id: 'us', title: 'Nilai US', sub: 'Ujian Sekolah', icon: <Award />, color: 'emerald' },
  ];

  const sortedStudents = [...students].sort((a, b) => (a.nama || '').localeCompare(b.nama || ''));

  if (loading) return <div className="h-screen flex items-center justify-center bg-slate-100 font-bold text-slate-500">Memuat Aplikasi...</div>;

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900 font-sans relative overflow-hidden">
      
      {toast.show && (
        <div className={`fixed top-8 left-1/2 -translate-x-1/2 z-[200] flex items-center gap-3 px-6 py-4 rounded-2xl shadow-2xl animate-in fade-in slide-in-from-top-4 duration-300 ${
          toast.type === 'success' ? 'bg-indigo-600 text-white' : 'bg-red-600 text-white'
        }`}>
          {toast.type === 'success' ? <CheckCircle2 size={20} /> : <AlertTriangle size={20} />}
          <span className="font-bold text-sm tracking-tight">{toast.message}</span>
        </div>
      )}

      {/* Sidebar */}
      <aside className="w-64 bg-white border-r border-slate-200 hidden lg:flex flex-col shrink-0 shadow-sm">
        <div className="p-8 flex items-center gap-4">
          <div className="bg-indigo-600 p-2 rounded-xl shadow-lg">
            <GraduationCap className="text-white" size={24} />
          </div>
          <span className="font-black text-xl tracking-tighter">E-Nilai</span>
        </div>
        <nav className="flex-1 px-4 py-4 space-y-2">
          <SidebarItem active={activeTab === 'dashboard'} onClick={() => setActiveTab('dashboard')} icon={<LayoutDashboard size={20} />} label="Dashboard" />
          <SidebarItem active={activeTab === 'students'} onClick={() => setActiveTab('students')} icon={<Users size={20} />} label="Data Siswa" />
          <SidebarItem active={activeTab === 'input-nilai'} onClick={() => { setActiveTab('input-nilai'); setSelectedSemester(null); }} icon={<BookOpen size={20} />} label="Input Nilai" />
          <SidebarItem active={activeTab === 'legger'} onClick={() => setActiveTab('legger')} icon={<FileSpreadsheet size={20} />} label="Legger Nilai" />
        </nav>
      </aside>

      <main className="flex-1 flex flex-col h-screen overflow-hidden">
        <header className="h-20 bg-white border-b border-slate-200 px-8 flex items-center justify-between shrink-0">
          <div className="flex items-center gap-3">
            <div className="w-2 h-2 bg-indigo-500 rounded-full animate-pulse"></div>
            <h2 className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{activeTab}</h2>
          </div>
          <div className="flex items-center gap-4">
             <div className="text-right hidden sm:block">
                <p className="text-xs font-bold text-slate-800 tracking-tight">Administrator</p>
             </div>
             <div className="w-10 h-10 rounded-2xl bg-slate-100 flex items-center justify-center text-slate-400">
                <User size={20} />
             </div>
          </div>
        </header>

        <div className="flex-1 overflow-y-auto p-6 lg:p-10">
          {activeTab === 'dashboard' && (
            <div className="max-w-6xl mx-auto space-y-6">
              <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                <StatCard label="Total Siswa" value={students.length} />
                <StatCard label="Laki-laki" value={students.filter(s => s.gender === 'Laki-laki').length} />
                <StatCard label="Perempuan" value={students.filter(s => s.gender === 'Perempuan').length} />
              </div>
              <div className="bg-white p-10 rounded-[2.5rem] border border-slate-200 text-center space-y-4">
                 <div className="w-20 h-20 bg-indigo-50 text-indigo-600 rounded-full flex items-center justify-center mx-auto">
                    <GraduationCap size={40} />
                 </div>
                 <h2 className="text-2xl font-black text-slate-800">Panel Nilai Digital</h2>
                 <p className="text-slate-400 text-sm max-w-md font-medium mx-auto">Kelola data siswa dan ekspor laporan nilai secara efisien dalam satu dashboard terpusat.</p>
              </div>
            </div>
          )}

          {activeTab === 'students' && (
            <div className="max-w-6xl mx-auto">
              <div className="flex flex-col md:flex-row items-center justify-between mb-8 gap-4">
                <div className="relative w-full max-w-md">
                  <Search className="absolute left-5 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
                  <input type="text" placeholder="Cari nama..." className="w-full pl-12 pr-6 py-4 rounded-2xl bg-white border border-slate-200 text-sm font-medium"
                    value={searchTerm} onChange={(e) => setSearchTerm(e.target.value)} />
                </div>
                <button onClick={() => { resetForm(); setIsModalOpen(true); }} 
                  className="w-full md:w-auto bg-indigo-600 text-white px-8 py-4 rounded-2xl font-black text-[10px] uppercase tracking-widest flex items-center justify-center gap-3">
                  <Plus size={18} /> Tambah Siswa
                </button>
              </div>

              <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden shadow-sm">
                <table className="w-full text-left">
                  <thead>
                    <tr className="bg-slate-50 border-b">
                      <th className="px-8 py-5 text-slate-400 font-black text-[10px] uppercase tracking-widest">Nama Siswa</th>
                      <th className="px-4 py-5 text-center text-slate-400 font-black text-[10px] uppercase tracking-widest">NISN</th>
                      <th className="px-4 py-5 text-center text-slate-400 font-black text-[10px] uppercase tracking-widest">Kelamin</th>
                      <th className="px-8 py-5 text-right text-slate-400 font-black text-[10px] uppercase tracking-widest">Aksi</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-50">
                    {students.filter(s => s.nama?.toLowerCase().includes(searchTerm.toLowerCase())).map(s => (
                      <tr key={s.id} className="hover:bg-slate-50 group">
                        <td className="px-8 py-5 font-bold text-slate-800">{s.nama}</td>
                        <td className="px-4 py-5 text-center font-mono font-bold text-slate-400 text-xs">{s.nisn}</td>
                        <td className="px-4 py-5 text-center">
                          <span className={`text-[9px] font-black uppercase px-3 py-1 rounded-full border ${s.gender === 'Perempuan' ? 'text-pink-600 bg-pink-50 border-pink-100' : 'text-indigo-600 bg-indigo-50 border-indigo-100'}`}>
                              {s.gender}
                          </span>
                        </td>
                        <td className="px-8 py-5 text-right">
                          <div className="flex justify-end gap-2 opacity-0 group-hover:opacity-100">
                            <button onClick={() => { setFormData({...s}); setEditingId(s.id); setIsModalOpen(true); }} className="p-2 text-slate-400 hover:text-indigo-600"><Edit2 size={16} /></button>
                            <button onClick={() => setDeleteConfirm({ show: true, id: s.id, name: s.nama })} className="p-2 text-slate-400 hover:text-red-600"><Trash2 size={16} /></button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {activeTab === 'input-nilai' && (
            <div className="max-w-full mx-auto space-y-8">
              {!selectedSemester ? (
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-6 max-w-6xl mx-auto">
                  {menuSemesters.map((item) => (
                    <button key={item.id} onClick={() => setSelectedSemester(item.id)}
                      className="group bg-white p-8 rounded-[2.5rem] border border-slate-200 hover:border-indigo-500 text-left flex flex-col gap-6 shadow-sm hover:shadow-xl transition-all">
                      <div className={`w-14 h-14 rounded-2xl flex items-center justify-center ${
                        item.color === 'emerald' ? 'bg-emerald-50 text-emerald-600' : 
                        item.color === 'amber' ? 'bg-amber-50 text-amber-600' :
                        item.color === 'blue' ? 'bg-blue-50 text-blue-600' : 'bg-indigo-50 text-indigo-600'
                      }`}>
                        {item.icon}
                      </div>
                      <div>
                        <h3 className="text-xl font-black text-slate-800">{item.title}</h3>
                        <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">{item.sub}</p>
                      </div>
                    </button>
                  ))}
                </div>
              ) : (
                <div className="bg-white rounded-[2.5rem] border border-slate-200 shadow-xl overflow-hidden">
                  <div className="p-8 bg-slate-50 border-b flex items-center justify-between">
                    <div className="flex items-center gap-5">
                        <button onClick={() => setSelectedSemester(null)} className="p-3 bg-white rounded-2xl text-slate-400 hover:text-indigo-600 border border-slate-200 shadow-sm transition-all">
                            <ArrowLeft size={20} />
                        </button>
                        <h3 className="text-xl font-black text-slate-800 uppercase tracking-tight">
                            {menuSemesters.find(m => m.id === selectedSemester)?.title} - {menuSemesters.find(m => m.id === selectedSemester)?.sub}
                        </h3>
                    </div>
                  </div>
                  <div className="overflow-x-auto">
                    <table className="w-full text-left">
                        <thead>
                            <tr className="bg-white border-b-2">
                                <th className="px-8 py-6 text-[10px] font-black text-slate-400 uppercase tracking-widest sticky left-0 bg-white">Siswa</th>
                                {mapelList.map(m => (
                                    <th key={m.key} className="px-3 py-6 text-[9px] font-black text-slate-400 uppercase text-center min-w-[90px]">{m.label}</th>
                                ))}
                                <th className="px-8 py-6 text-[10px] font-black text-slate-400 uppercase text-center">Aksi</th>
                            </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-50">
                            {sortedStudents.map(s => (
                                <tr key={s.id} className="hover:bg-indigo-50/30 group transition-colors">
                                    <td className="px-8 py-5 sticky left-0 bg-white group-hover:bg-indigo-50/50">
                                        <div className="font-bold text-slate-700">{s.nama}</div>
                                        <div className="text-[9px] font-bold text-slate-400 font-mono uppercase">{s.nisn}</div>
                                    </td>
                                    {mapelList.map(m => (
                                        <td key={m.key} className="px-2 py-5">
                                            <input 
                                                type="number" min="0" max="100" step="0.01"
                                                value={tempNilai[s.id]?.[mapelFullNames[m.key]] || ''}
                                                onChange={(e) => handleTempNilaiChange(s.id, m.key, e.target.value)}
                                                className="w-full bg-slate-50 px-3 py-3 rounded-xl text-center font-black text-slate-800 outline-none ring-1 ring-slate-200 focus:ring-2 focus:ring-indigo-500"
                                            />
                                        </td>
                                    ))}
                                    <td className="px-8 py-5 text-center">
                                        <button onClick={() => handleSaveNilaiSiswa(s.id)} className="p-3 bg-white hover:bg-indigo-600 text-slate-300 hover:text-white rounded-xl border border-slate-200 shadow-sm transition-all flex items-center justify-center mx-auto">
                                            <Save size={16} />
                                        </button>
                                    </td>
                                </tr>
                            ))}
                        </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {activeTab === 'legger' && (
            <div className="max-w-full mx-auto">
               <div className="bg-white rounded-[2.5rem] border border-slate-200 shadow-xl overflow-hidden">
                  <div className="p-8 border-b flex flex-col md:flex-row md:items-center justify-between gap-4">
                      <div>
                          <h2 className="text-2xl font-black text-slate-800 uppercase tracking-tight">Legger Nilai</h2>
                          <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest mt-1">Rekap Nilai Akhir & Peringkat Siswa</p>
                      </div>
                      <div className="flex flex-wrap gap-2">
                         <button onClick={() => window.print()} className="flex items-center gap-2 px-5 py-3 bg-slate-100 text-slate-600 rounded-xl font-bold text-[10px] uppercase tracking-widest hover:bg-slate-200">
                            <Printer size={16} /> Cetak
                         </button>
                         <button onClick={exportToExcel} className="flex items-center gap-2 px-5 py-3 bg-emerald-600 text-white rounded-xl font-bold text-[10px] uppercase tracking-widest hover:bg-emerald-700 shadow-lg shadow-emerald-100 transition-all">
                            <FileSpreadsheet size={16} /> Excel
                         </button>
                         <button onClick={exportToPDF} className="flex items-center gap-2 px-5 py-3 bg-red-600 text-white rounded-xl font-bold text-[10px] uppercase tracking-widest hover:bg-red-700 shadow-lg shadow-red-100 transition-all">
                            <FileText size={16} /> PDF
                         </button>
                      </div>
                  </div>

                  <div className="overflow-x-auto">
                      <table className="w-full text-[11px] border-collapse min-w-[1500px]">
                          <thead>
                              <tr className="bg-slate-50">
                                  <th rowSpan={2} className="px-4 py-4 border border-slate-200 text-center font-black uppercase w-10">No</th>
                                  <th rowSpan={2} className="px-6 py-4 border border-slate-200 font-black uppercase text-left sticky left-0 bg-slate-50 z-20 shadow-md">Siswa</th>
                                  {mapelList.map(m => (
                                      <th key={m.key} colSpan={4} className="px-2 py-3 border border-slate-200 text-center font-black uppercase bg-indigo-50/30 text-indigo-700">{m.label}</th>
                                  ))}
                                  <th rowSpan={2} className="px-4 py-4 border border-slate-200 text-center font-black uppercase bg-slate-100">Rata-rata NA</th>
                                  <th rowSpan={2} className="px-4 py-4 border border-slate-200 text-center font-black uppercase bg-indigo-600 text-white">Rank</th>
                              </tr>
                              <tr className="bg-slate-50/50">
                                  {mapelList.map(m => (
                                      <React.Fragment key={`${m.key}-sub`}>
                                          <th className="px-2 py-2 border border-slate-200 text-center font-bold text-[8px] uppercase text-slate-400">Smtr</th>
                                          <th className="px-2 py-2 border border-slate-200 text-center font-bold text-[8px] uppercase text-slate-400">US</th>
                                          <th className="px-2 py-2 border border-slate-200 text-center font-black text-[9px] text-indigo-600">NA</th>
                                          <th className="px-2 py-2 border border-slate-200 text-center font-bold text-[8px] text-slate-400">Ket</th>
                                      </React.Fragment>
                                  ))}
                              </tr>
                          </thead>
                          <tbody>
                              {getLeggerWithRankings().sort((a,b) => (a.nama || '').localeCompare(b.nama || '')).map((s, index) => (
                                  <tr key={s.id} className="hover:bg-slate-50 transition-colors">
                                      <td className="px-4 py-4 border border-slate-100 text-center font-bold text-slate-400">{index + 1}</td>
                                      <td className="px-6 py-4 border border-slate-100 sticky left-0 bg-white shadow-sm z-10 font-black text-slate-800 whitespace-nowrap">{s.nama}</td>
                                      {mapelList.map(m => {
                                          const stats = calculateMapelData(s, m.key);
                                          return (
                                              <React.Fragment key={`${s.id}-${m.key}`}>
                                                  <td className="px-2 py-4 border border-slate-100 text-center font-bold">{stats.avgSemester.toFixed(2)}</td>
                                                  <td className="px-2 py-4 border border-slate-100 text-center font-bold">{parseFloat(stats.us).toFixed(2)}</td>
                                                  <td className="px-2 py-4 border border-slate-100 text-center font-black bg-indigo-50/20 text-indigo-700">{stats.na.toFixed(2)}</td>
                                                  <td className="px-2 py-4 border border-slate-100 text-center">
                                                      <span className={`px-2 py-0.5 rounded text-[8px] font-black ${stats.na >= 75 ? 'text-emerald-700 bg-emerald-50' : 'text-red-700 bg-red-50'}`}>
                                                          {stats.na >= 75 ? 'T' : 'BT'}
                                                      </span>
                                                  </td>
                                              </React.Fragment>
                                          );
                                      })}
                                      <td className="px-4 py-4 border border-slate-100 text-center font-black text-lg bg-slate-50">{s.finalAvgNA.toFixed(2)}</td>
                                      <td className="px-4 py-4 border border-slate-100 text-center">
                                          <div className={`w-10 h-10 rounded-xl flex items-center justify-center mx-auto font-black ${s.rank <= 3 ? 'bg-amber-100 text-amber-700' : 'bg-slate-100 text-slate-400'}`}>
                                              {s.rank}
                                          </div>
                                      </td>
                                  </tr>
                              ))}
                          </tbody>
                      </table>
                  </div>
               </div>
            </div>
          )}
        </div>
      </main>

      {/* Modal Siswa */}
      {isModalOpen && (
        <div className="fixed inset-0 bg-slate-900/80 backdrop-blur-md z-[150] flex items-center justify-center p-4">
          <div className="bg-white rounded-[2.5rem] w-full max-w-xl shadow-2xl animate-in zoom-in-95 duration-300 overflow-hidden">
            <div className="p-8 border-b flex justify-between items-center bg-slate-50/50">
              <h2 className="text-xl font-black text-slate-800 uppercase tracking-tight">{editingId ? 'Edit Siswa' : 'Tambah Siswa'}</h2>
              <button onClick={resetForm} className="p-3 text-slate-400 hover:text-slate-800 transition-colors"><X size={20} /></button>
            </div>
            <form onSubmit={handleSubmitSiswa} className="p-10 space-y-6">
              <InputField label="Nama Lengkap" value={formData.nama} onChange={val => setFormData({...formData, nama: val})} placeholder="Nama Siswa..." />
              <InputField label="NISN" value={formData.nisn} onChange={val => setFormData({...formData, nisn: val})} placeholder="1234567890" isMono />
              <div className="space-y-3">
                <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-2">Kelamin</label>
                <div className="flex gap-4">
                  {['Laki-laki', 'Perempuan'].map(g => (
                    <button key={g} type="button" onClick={() => setFormData({...formData, gender: g})}
                      className={`flex-1 py-4 rounded-2xl font-black text-[10px] uppercase border-2 transition-all ${
                        formData.gender === g ? 'bg-indigo-600 border-indigo-600 text-white shadow-lg shadow-indigo-100' : 'bg-slate-50 border-slate-100 text-slate-400'
                      }`}>{g}</button>
                  ))}
                </div>
              </div>
              <button type="submit" className="w-full py-5 bg-indigo-600 text-white font-black rounded-2xl shadow-xl shadow-indigo-100 hover:bg-indigo-700 transition-all uppercase tracking-widest text-[10px]">
                <Save size={18} className="inline mr-3" /> Simpan Data
              </button>
            </form>
          </div>
        </div>
      )}

      {/* Delete Confirmation */}
      {deleteConfirm.show && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[200] flex items-center justify-center p-4">
            <div className="bg-white rounded-[2rem] p-10 max-w-sm w-full text-center space-y-6 shadow-2xl">
                <div className="w-16 h-16 bg-red-50 text-red-500 rounded-full flex items-center justify-center mx-auto">
                    <AlertTriangle size={32} />
                </div>
                <h3 className="text-lg font-black uppercase tracking-tight">Hapus Data?</h3>
                <p className="text-slate-500 text-xs font-bold leading-relaxed">Yakin ingin menghapus <b>{deleteConfirm.name}</b>? Tindakan ini tidak dapat dibatalkan.</p>
                <div className="flex flex-col gap-3 pt-4">
                    <button onClick={async () => {
                        await deleteDoc(doc(db, 'artifacts', appId, 'public', 'data', 'students_v3', deleteConfirm.id));
                        setDeleteConfirm({show:false, id:null, name:''});
                        showToast("Siswa dihapus");
                    }} className="w-full py-4 bg-red-600 text-white rounded-2xl font-black text-[10px] uppercase tracking-widest">Hapus Sekarang</button>
                    <button onClick={() => setDeleteConfirm({show:false, id:null, name:''})} className="w-full py-4 bg-slate-100 text-slate-400 rounded-2xl font-black text-[10px] uppercase tracking-widest">Batal</button>
                </div>
            </div>
        </div>
      )}
    </div>
  );
};

const SidebarItem = ({ icon, label, active, onClick }) => (
  <button onClick={onClick} className={`w-full flex items-center gap-4 px-5 py-4 rounded-2xl font-black text-[10px] uppercase tracking-widest transition-all ${
    active ? 'bg-indigo-600 text-white shadow-xl shadow-indigo-100 scale-[1.02]' : 'text-slate-400 hover:bg-slate-50 hover:text-indigo-600'
  }`}>{icon}{label}</button>
);

const StatCard = ({ label, value }) => (
  <div className="bg-white p-8 rounded-3xl border border-slate-200 shadow-sm transition-all hover:scale-[1.02]">
    <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest mb-2">{label}</p>
    <h3 className="text-4xl font-black text-slate-800 tracking-tight">{value}</h3>
  </div>
);

const InputField = ({ label, value, onChange, placeholder, isMono }) => (
  <div className="space-y-2">
    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest ml-2">{label}</label>
    <input required type="text" placeholder={placeholder} value={value} onChange={e => onChange(e.target.value)}
      className={`w-full px-6 py-4 bg-slate-50 rounded-2xl border border-slate-100 outline-none transition-all font-bold text-slate-700 ${isMono ? 'font-mono uppercase' : ''}`} />
  </div>
);

export default App;