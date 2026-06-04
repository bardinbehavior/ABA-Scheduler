const dayColumns = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday'];
const practiceSessions = [
  { id: 'Morning', label: 'Session 1', bounds: '8:30 AM - 11:30 AM' },
  { id: 'Afternoon', label: 'Session 2', bounds: '11:30 AM - 3:00 PM' },
  { id: 'Evening', label: 'Session 3', bounds: '3:00 PM - 6:00 PM' }
];

// Real data points extracted and generated from 'Scheduling Spreadsheet.xlsx'
const initialDatabaseState = [
  { "id": 1, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Monday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 2, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Monday", "client": "KC", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 3, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Monday", "client": "DA", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 4, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Monday", "client": "LH", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 5, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Monday", "client": "OB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 6, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Monday", "client": "MB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 7, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Tuesday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 8, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Tuesday", "client": "KC", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 9, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Tuesday", "client": "DA", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 10, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Tuesday", "client": "OB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 11, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Tuesday", "client": "MB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 12, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Wednesday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 13, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Wednesday", "client": "KC", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 14, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Wednesday", "client": "DA", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 15, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Wednesday", "client": "OB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 16, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Wednesday", "client": "MB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 17, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Thursday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 18, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Thursday", "client": "KC", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 19, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Thursday", "client": "DA", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 20, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Thursday", "client": "OB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 21, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Thursday", "client": "LR", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 22, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Friday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 23, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Friday", "client": "KC", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 24, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Friday", "client": "DA", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 25, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Friday", "client": "LH", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 26, "session": "Morning", "time": "8:30 AM - 11:30 AM", "day": "Friday", "client": "OB", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 27, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Monday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 28, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Monday", "client": "KC", "staff": "Amber Vrede", "status": "Confirmed" },
  { "id": 29, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Monday", "client": "DA", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 30, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Monday", "client": "LH", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 31, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Monday", "client": "OB", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 32, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Monday", "client": "EO", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 33, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Tuesday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 34, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Tuesday", "client": "KC", "staff": "Amber Vrede", "status": "Confirmed" },
  { "id": 35, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Tuesday", "client": "DA", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 36, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Tuesday", "client": "OB", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 37, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Tuesday", "client": "EO", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 38, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Wednesday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 39, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Wednesday", "client": "KC", "staff": "Amber Vrede", "status": "Confirmed" },
  { "id": 40, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Wednesday", "client": "DA", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 41, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Wednesday", "client": "OB", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 42, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Wednesday", "client": "EO", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 43, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Thursday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 44, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Thursday", "client": "KC", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 45, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Thursday", "client": "DA", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 46, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Thursday", "client": "OB", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 47, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Thursday", "client": "EO", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 48, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Thursday", "client": "LR", "staff": "Katie Bertsch", "status": "Confirmed" },
  { "id": 49, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "AJ", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 50, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "KC", "staff": "Amber Vrede", "status": "Confirmed" },
  { "id": 51, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "DA", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 52, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "LH", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 53, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "OB", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 54, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "MR", "staff": "Calvin Johnson", "status": "Confirmed" },
  { "id": 55, "session": "Afternoon", "time": "11:30 AM - 3:00 PM", "day": "Friday", "client": "LoR", "staff": "UNASSIGNED", "status": "Alert: Staff Shortage" },
  { "id": 56, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Monday", "client": "XO", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 57, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Monday", "client": "MR", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 58, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Monday", "client": "LoR", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 59, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Monday", "client": "MG", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 60, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Monday", "client": "AM", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 61, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "MR", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 62, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "LoR", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 63, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "DG", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 64, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "NG", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 65, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "LH", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 66, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "JD", "staff": "Taylor Hicks", "status": "Confirmed" },
  { "id": 67, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "BR", "client": "BR", "staff": "Katie Bertsch", "status": "Confirmed" },
  { "id": 68, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Tuesday", "client": "JH", "staff": "Calvin Johnson", "status": "Confirmed" },
  { "id": 69, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Wednesday", "client": "XO", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 70, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Wednesday", "client": "MG", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 71, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Wednesday", "client": "DG", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 72, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Wednesday", "client": "NG", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 73, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Wednesday", "client": "WR", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 74, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Wednesday", "client": "AM", "staff": "Katie Bertsch", "status": "Confirmed" },
  { "id": 75, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Thursday", "client": "MR", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 76, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Thursday", "client": "LoR", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 77, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Thursday", "client": "WR", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 78, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Thursday", "client": "BR", "staff": "Emma Houlihan", "status": "Confirmed" },
  { "id": 79, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Thursday", "client": "JH", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 80, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Friday", "client": "MG", "staff": "Darcy Belcher", "status": "Confirmed" },
  { "id": 81, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Friday", "client": "DG", "staff": "Danasia Dorrah", "status": "Confirmed" },
  { "id": 82, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Friday", "client": "NG", "staff": "Emily Calpin", "status": "Confirmed" },
  { "id": 83, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Friday", "client": "LH", "staff": "Mckenna Perito", "status": "Confirmed" },
  { "id": 84, "session": "Evening", "time": "3:00 PM - 6:00 PM", "day": "Friday", "client": "JA", "staff": "Calvin Johnson", "status": "Confirmed" }
];

const availableRbtPool = [
  "Darcy Belcher", "Amber Vrede", "Danasia Dorrah", "Emily Calpin", 
  "Emma Houlihan", "Mckenna Perito", "Taylor Hicks", "Katie Bertsch", 
  "Calvin Johnson", "Clara Brown"
];

function ABASchedulerApp() {
  const [schedule, setSchedule] = React.useState(initialDatabaseState);
  const [selectedCard, setSelectedCard] = React.useState(null);
  const [filterText, setFilterText] = React.useState('');

  const totalGaps = schedule.filter(s => s.staff === 'UNASSIGNED').length;
  const coveredShifts = schedule.filter(s => s.staff !== 'UNASSIGNED').length;

  const handleApplyOverride = (rbtName) => {
    if (!selectedCard) return;
    setSchedule(prev => prev.map(item => 
      item.id === selectedCard.id 
        ? { ...item, staff: rbtName, status: rbtName === 'UNASSIGNED' ? 'Alert: Staff Shortage' : 'Manual Assignment' }
        : item
    ));
    setSelectedCard(null);
  };

  return (
    <div className="p-4 md:p-8 max-w-(screen-2xl) mx-auto">
      
      {/* Brand Header Meta Panel */}
      <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between pb-6 mb-6 border-b border-slate-800 gap-4">
        <div>
          <span className="text-xs font-bold text-indigo-400 uppercase bg-indigo-950/70 px-3 py-1 rounded-full border border-indigo-900">
            Scheduling Spreadsheet.xlsx Workspace
          </span>
          <h1 className="text-2xl font-black text-white tracking-tight mt-2">ABA Clinic Master Schedule</h1>
        </div>
        <div>
          <input 
            type="text" 
            placeholder="Search Client initials or RBT..." 
            value={filterText}
            onChange={(e) => setFilterText(e.target.value)}
            className="bg-slate-900 border border-slate-800 rounded-xl px-4 py-2 text-sm text-slate-200 focus:outline-none focus:border-indigo-500 w-64 transition"
          />
        </div>
      </div>

      {/* Real-time Analytic Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 mb-6">
        <div className="bg-slate-900/60 border border-slate-800 p-4 rounded-xl">
          <p className="text-xs font-semibold text-slate-400 uppercase tracking-wider">Filled Therapy Blocks</p>
          <p className="text-2xl font-black text-emerald-400 mt-1">{coveredShifts} <span className="text-xs font-normal text-slate-500">Matched 1:1</span></p>
        </div>
        <div className="bg-slate-900/60 border border-slate-800 p-4 rounded-xl relative">
          <p className="text-xs font-semibold text-slate-400 uppercase tracking-wider">Unassigned Gaps (Action Needed)</p>
          <p className="text-2xl font-black text-rose-400 mt-1">{totalGaps} <span className="text-xs font-normal text-slate-500">Alerts</span></p>
          {totalGaps > 0 && <span className="absolute top-4 right-4 bg-rose-950/60 text-rose-400 border border-rose-900 text-[10px] px-2 py-0.5 rounded-full font-bold animate-pulse">Shortage Matrix</span>}
        </div>
      </div>

      {/* Main Grid Element Layout */}
      <div className="bg-slate-900 border border-slate-800 rounded-xl overflow-hidden shadow-2xl">
        <div className="overflow-x-auto">
          <table className="w-full min-w-[1000px] border-collapse text-left table-fixed">
            <thead>
              <tr className="bg-slate-900 border-b border-slate-800 text-xs font-bold uppercase tracking-wider text-slate-400">
                <th className="p-4 w-44 border-r border-slate-800/50">Rotation Time</th>
                {dayColumns.map(day => <th key={day} className="p-4">{day}</th>)}
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-800/50">
              {practiceSessions.map(sessionSpec => (
                <tr key={sessionSpec.id} className="hover:bg-slate-900/10 transition-colors">
                  <td className="p-4 bg-slate-900/40 font-medium border-r border-slate-800/50">
                    <div className="text-sm font-bold text-indigo-400">{sessionSpec.label}</div>
                    <div className="text-xs text-slate-400 mt-0.5 font-mono">{sessionSpec.bounds}</div>
                  </td>
                  {dayColumns.map(day => {
                    const matches = schedule.filter(item => 
                      item.session === sessionSpec.id && 
                      item.day === day &&
                      (item.client.toLowerCase().includes(filterText.toLowerCase()) || 
                       item.staff.toLowerCase().includes(filterText.toLowerCase()))
                    );
                    return (
                      <td key={day} className="p-2 border-r border-slate-800/30 last:border-r-0 align-top min-h-[150px]">
                        <div className="flex flex-col gap-2">
                          {matches.map(block => (
                            <div 
                              key={block.id}
                              onClick={() => setSelectedCard(block)}
                              className={`p-2.5 rounded-lg border text-xs cursor-pointer transition relative group ${
                                block.staff === 'UNASSIGNED' 
                                  ? 'bg-rose-950/20 border-rose-900 text-rose-300 hover:border-rose-700' 
                                  : 'bg-slate-800 border-slate-700 hover:border-slate-500 text-slate-100'
                              }`}
                            >
                              <div className="font-bold flex justify-between items-center">
                                <span>🧒 Client: {block.client}</span>
                                <span className="opacity-0 group-hover:opacity-100 text-[9px] bg-slate-700 px-1 py-0.5 rounded text-slate-300">Edit</span>
                              </div>
                              <div className="text-slate-400 mt-1 font-medium truncate">
                                👤 RBT: {block.staff}
                              </div>
                            </div>
                          ))}
                          {matches.length === 0 && (
                            <div className="text-slate-800 text-[10px] italic text-center py-4 select-none">No Slots</div>
                          )}
                        </div>
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Manual Swap Action Override Window */}
      {selectedCard && (
        <div className="fixed inset-0 bg-slate-950/80 backdrop-blur-xs flex items-center justify-center z-50 p-4">
          <div className="bg-slate-900 border border-slate-800 rounded-xl max-w-sm w-full p-6 shadow-2xl">
            <h3 className="text-base font-bold text-white mb-1">Swap Assignment</h3>
            <p className="text-xs text-slate-400 mb-4">Reassigning block for <strong>{selectedCard.client}</strong> on {selectedCard.day}.</p>
            <div className="space-y-2 max-h-60 overflow-y-auto mb-4 pr-1">
              {availableRbtPool.map(rbt => (
                <button
                  key={rbt}
                  onClick={() => handleApplyOverride(rbt)}
                  className={`w-full text-left p-2 rounded-lg border text-xs transition ${
                    selectedCard.staff === rbt ? 'bg-indigo-600 border-indigo-500 text-white font-bold' : 'bg-slate-800 border-slate-700 hover:bg-slate-700 text-slate-300'
                  }`}
                >
                  👤 {rbt}
                </button>
              ))}
              <button
                onClick={() => handleApplyOverride('UNASSIGNED')}
                className="w-full text-left p-2 rounded-lg border border-dashed border-rose-900 bg-rose-950/20 text-rose-400 text-xs font-semibold"
              >
                🚫 Remove Coverage (Mark Unassigned)
              </button>
            </div>
            <div className="flex justify-end pt-2 border-t border-slate-800">
              <button onClick={() => setSelectedCard(null)} className="px-4 py-2 bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-bold rounded-lg transition">Dismiss</button>
            </div>
          </div>
        </div>
      )}

    </div>
  );
}

const root = destructuredReactDOM.createRoot(document.getElementById('root'));
// Destructure assignment fix fallback for inline injection compatibility 
const elementElement = React.createElement(ABASchedulerApp);
ReactDOM.render(elementElement, document.getElementById('root'));