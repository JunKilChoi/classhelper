import React, { useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";

const DAYS = ["월", "화", "수", "목", "금"];

const makeSeatId = (section, row, pos) => `${section}-${row}-${pos}`;

function shuffle(array) {
  const copy = [...array];
  for (let i = copy.length - 1; i > 0; i -= 1) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

function App() {
  const [page, setPage] = useState("seats");
  const [students, setStudents] = useState([]);
  const [seatConfig, setSeatConfig] = useState({
    sections: 3,
    rows: 4,
    seatsPerDesk: 2,
    genderRule: "ignore",
  });
  const [seatMap, setSeatMap] = useState({});
  const [lockedSeats, setLockedSeats] = useState(new Set());
  const [selectedSeat, setSelectedSeat] = useState(null);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [roles, setRoles] = useState([
    { id: crypto.randomUUID(), name: "교실 쓸기", description: "1분단 창가쪽", count: 1, frequency: "days", days: ["수", "금"] },
    { id: crypto.randomUUID(), name: "휴대폰", description: "아침 조회 전 수거 확인", count: 2, frequency: "daily", days: [] },
  ]);
  const [roleAssignments, setRoleAssignments] = useState([]);
  const fileInputRef = useRef(null);
  const roleFileInputRef = useRef(null);

  const seats = useMemo(() => {
    const result = [];
    for (let section = 1; section <= seatConfig.sections; section += 1) {
      for (let row = 1; row <= seatConfig.rows; row += 1) {
        for (let pos = 1; pos <= seatConfig.seatsPerDesk; pos += 1) {
          result.push({
            id: makeSeatId(section, row, pos),
            section,
            row,
            pos,
          });
        }
      }
    }
    return result;
  }, [seatConfig]);

  const studentById = useMemo(
    () => Object.fromEntries(students.map((s) => [s.id, s])),
    [students]
  );

  const normalizeGender = (value) => {
    const v = String(value ?? "").trim();
    if (["남", "남자", "M", "m", "male", "Male"].includes(v)) return "남";
    if (["여", "여자", "F", "f", "female", "Female"].includes(v)) return "여";
    return "";
  };

  const downloadTemplate = () => {
    const rows = [
      { 번호: 1, 이름: "김민수", 성별: "남" },
      { 번호: 2, 이름: "이서연", 성별: "여" },
      { 번호: 3, 이름: "박준호", 성별: "남" },
    ];
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 10 }, { wch: 16 }, { wch: 10 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "학생명렬");
    XLSX.writeFile(wb, "학생명렬_양식.xlsx");
  };

  const downloadRoleTemplate = () => {
    const rows = [
      { 역할명: "교실 쓸기", 설명: "1분단 창가쪽", 인원수: 1, 수행주기: "특정요일", 담당요일: "수,금" },
      { 역할명: "휴대폰", 설명: "아침 조회 전 수거 확인", 인원수: 2, 수행주기: "매일", 담당요일: "" },
    ];
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 18 }, { wch: 28 }, { wch: 10 }, { wch: 14 }, { wch: 18 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "역할");
    XLSX.writeFile(wb, "역할_양식.xlsx");
  };

  const normalizeRoleDays = (value) => {
    const raw = String(value ?? "").trim();
    if (!raw) return [];
    return DAYS.filter((day) => raw.includes(day));
  };

  const handleRoleExcelUpload = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer);
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });

      const parsed = rows
        .map((row) => {
          const name = String(row["역할명"] ?? row["역할"] ?? "").trim();
          const description = String(row["설명"] ?? row["역할설명"] ?? "").trim();
          const countRaw = row["인원수"] ?? row["명수"] ?? row["인원"] ?? 1;
          const count = Math.max(1, Number(countRaw) || 1);

          const frequencyRaw = String(row["수행주기"] ?? row["주기"] ?? "").trim();
          const days = normalizeRoleDays(row["담당요일"] ?? row["요일"] ?? "");
          const frequency =
            frequencyRaw.includes("매일") || (!frequencyRaw && days.length === 0)
              ? "daily"
              : "days";

          return {
            id: crypto.randomUUID(),
            name,
            description,
            count,
            frequency,
            days: frequency === "daily" ? [] : days,
          };
        })
        .filter((role) => role.name);

      if (parsed.length === 0) {
        alert("역할을 찾지 못했습니다. 양식의 '역할명', '설명', '인원수', '수행주기', '담당요일' 열을 확인해 주세요.");
        return;
      }

      setRoles(parsed);
      setRoleAssignments([]);
    } catch (error) {
      console.error(error);
      alert("역할 엑셀 파일을 읽지 못했습니다.");
    } finally {
      event.target.value = "";
    }
  };

  const handleExcelUpload = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer);
      const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });

      const parsed = rows
        .map((row, index) => {
          const number = row["번호"] ?? row["No"] ?? row["no"] ?? row["학번"] ?? "";
          const name = row["이름"] ?? row["성명"] ?? row["학생명"] ?? "";
          const gender = normalizeGender(row["성별"] ?? row["성"] ?? "");
          return {
            id: `student-${index}-${String(number)}-${String(name)}`,
            number: String(number).trim(),
            name: String(name).trim(),
            gender,
          };
        })
        .filter((s) => s.name);

      if (parsed.length === 0) {
        alert("학생 이름을 찾지 못했습니다. 양식의 '번호', '이름', '성별' 열을 확인해 주세요.");
        return;
      }

      setStudents(parsed);
      setSeatMap({});
      setLockedSeats(new Set());
      setRoleAssignments([]);
      setSelectedSeat(null);
    } catch (error) {
      console.error(error);
      alert("엑셀 파일을 읽지 못했습니다.");
    } finally {
      event.target.value = "";
    }
  };

  const pairingGroups = () => {
    const groups = [];
    for (let section = 1; section <= seatConfig.sections; section += 1) {
      for (let row = 1; row <= seatConfig.rows; row += 1) {
        const group = [];
        for (let pos = 1; pos <= seatConfig.seatsPerDesk; pos += 1) {
          group.push(makeSeatId(section, row, pos));
        }
        groups.push(group);
      }
    }
    return groups;
  };

  const buildGenderAwareOrder = (pool) => {
    if (seatConfig.seatsPerDesk !== 2 || seatConfig.genderRule === "ignore") {
      return shuffle(pool);
    }

    const male = shuffle(pool.filter((s) => s.gender === "남"));
    const female = shuffle(pool.filter((s) => s.gender === "여"));
    const unknown = shuffle(pool.filter((s) => !["남", "여"].includes(s.gender)));

    const ordered = [];

    if (seatConfig.genderRule === "mixed") {
      while (male.length && female.length) {
        ordered.push(male.pop(), female.pop());
      }
      ordered.push(...shuffle([...male, ...female, ...unknown]));
      return ordered;
    }

    if (seatConfig.genderRule === "same") {
      while (male.length >= 2) ordered.push(male.pop(), male.pop());
      while (female.length >= 2) ordered.push(female.pop(), female.pop());
      ordered.push(...shuffle([...male, ...female, ...unknown]));
      return ordered;
    }

    return shuffle(pool);
  };

  const randomizeSeats = () => {
    if (students.length === 0) {
      alert("먼저 학생 명렬 엑셀을 업로드해 주세요.");
      return;
    }

    const validSeatIds = new Set(seats.map((s) => s.id));
    const next = {};
    const occupiedStudentIds = new Set();

    Object.entries(seatMap).forEach(([seatId, studentId]) => {
      if (validSeatIds.has(seatId) && lockedSeats.has(seatId) && studentId) {
        next[seatId] = studentId;
        occupiedStudentIds.add(studentId);
      }
    });

    const pool = students.filter((s) => !occupiedStudentIds.has(s.id));
    const order = buildGenderAwareOrder(pool);

    const freeSeats = seats.filter((s) => !(s.id in next));
    freeSeats.forEach((seat, index) => {
      next[seat.id] = order[index]?.id ?? null;
    });

    setSeatMap(next);
    setSelectedSeat(null);
  };

  const randomizePartnersOnly = () => {
    if (seatConfig.seatsPerDesk !== 2) {
      alert("짝 바꾸기는 2인 짝 자리에서 사용할 수 있습니다.");
      return;
    }
    if (students.length === 0) return;

    const groups = pairingGroups();
    const currentIds = seats.map((s) => seatMap[s.id]).filter(Boolean);
    if (currentIds.length === 0) {
      randomizeSeats();
      return;
    }

    const lockedStudentIds = new Set(
      [...lockedSeats].map((seatId) => seatMap[seatId]).filter(Boolean)
    );

    const movableStudents = shuffle(
      currentIds
        .filter((id) => !lockedStudentIds.has(id))
        .map((id) => studentById[id])
        .filter(Boolean)
    );

    const ordered = buildGenderAwareOrder(movableStudents);
    let cursor = 0;
    const next = { ...seatMap };

    groups.forEach((group) => {
      group.forEach((seatId) => {
        if (lockedSeats.has(seatId)) return;
        next[seatId] = ordered[cursor]?.id ?? null;
        cursor += 1;
      });
    });

    setSeatMap(next);
    setSelectedSeat(null);
  };

  const toggleLock = (seatId) => {
    setLockedSeats((prev) => {
      const next = new Set(prev);
      if (next.has(seatId)) next.delete(seatId);
      else next.add(seatId);
      return next;
    });
  };

  const handleSeatClick = (seatId) => {
    if (!seatMap[seatId]) return;
    if (!selectedSeat) {
      setSelectedSeat(seatId);
      return;
    }
    if (selectedSeat === seatId) {
      setSelectedSeat(null);
      return;
    }

    setSeatMap((prev) => {
      const next = { ...prev };
      [next[selectedSeat], next[seatId]] = [next[seatId], next[selectedSeat]];
      return next;
    });
    setSelectedSeat(null);
  };

  const updateSeatConfig = (key, value) => {
    setSeatConfig((prev) => ({ ...prev, [key]: value }));
  };

  const addRole = () => {
    setRoles((prev) => [
      ...prev,
      { id: crypto.randomUUID(), name: "", description: "", count: 1, frequency: "daily", days: [] },
    ]);
  };

  const updateRole = (id, patch) => {
    setRoles((prev) => prev.map((r) => (r.id === id ? { ...r, ...patch } : r)));
  };

  const removeRole = (id) => {
    setRoles((prev) => prev.filter((r) => r.id !== id));
    setRoleAssignments((prev) => prev.filter((a) => a.roleId !== id));
  };

  const toggleRoleDay = (role, day) => {
    const nextDays = role.days.includes(day)
      ? role.days.filter((d) => d !== day)
      : [...role.days, day];
    updateRole(role.id, { days: nextDays });
  };

  const makeRoleSlots = () => {
    const slots = [];
    roles.forEach((role) => {
      if (!role.name.trim()) return;
      if (role.frequency === "daily") {
        for (let i = 0; i < Math.max(1, Number(role.count) || 1); i += 1) {
          slots.push({
            slotId: `${role.id}-daily-${i}`,
            roleId: role.id,
            roleName: role.name,
            description: role.description,
            dayLabel: "매일",
          });
        }
      } else {
        role.days.forEach((day) => {
          for (let i = 0; i < Math.max(1, Number(role.count) || 1); i += 1) {
            slots.push({
              slotId: `${role.id}-${day}-${i}`,
              roleId: role.id,
              roleName: role.name,
              description: role.description,
              dayLabel: `${day}요일`,
            });
          }
        });
      }
    });
    return slots;
  };

  const randomizeRoles = () => {
    if (students.length === 0) {
      alert("먼저 학생 명렬 엑셀을 업로드해 주세요.");
      return;
    }

    const slots = makeRoleSlots();
    if (slots.length === 0) {
      alert("배정할 역할을 먼저 만들어 주세요.");
      return;
    }

    if (slots.length > students.length) {
      alert(`필요 인원 ${slots.length}명인데 학생은 ${students.length}명입니다.\n'한 학생당 한 역할' 규칙으로는 배정할 수 없습니다.`);
      return;
    }

    const shuffledStudents = shuffle(students);
    setRoleAssignments(
      slots.map((slot, index) => ({ ...slot, studentId: shuffledStudents[index].id }))
    );
  };

  const setAssignmentStudent = (slotId, studentId) => {
    const current = roleAssignments.find((a) => a.slotId === slotId);
    const other = roleAssignments.find((a) => a.studentId === studentId);

    setRoleAssignments((prev) =>
      prev.map((a) => {
        if (a.slotId === slotId) return { ...a, studentId };
        if (other && a.slotId === other.slotId) {
          return { ...a, studentId: current?.studentId ?? "" };
        }
        return a;
      })
    );
  };

  const groupedAssignments = useMemo(() => {
    const groups = [];
    roles.forEach((role) => {
      const items = roleAssignments.filter((a) => a.roleId === role.id);
      if (items.length) groups.push({ role, items });
    });
    return groups;
  }, [roles, roleAssignments]);

  return (
    <div className="app-shell">
      <aside className="sidebar">
        <div>
          <div className="brand">
            <div className="brand-icon">🏫</div>
            <div>
              <strong>학급 도우미</strong>
              <span>자리 · 역할 랜덤 배정</span>
            </div>
          </div>

          <nav className="nav">
            <button className={page === "seats" ? "active" : ""} onClick={() => setPage("seats")}>
              <span>🪑</span> 자리 바꾸기
            </button>
            <button className={page === "roles" ? "active" : ""} onClick={() => setPage("roles")}>
              <span>🧹</span> 역할 정하기
            </button>
          </nav>
        </div>

        <div className="student-tools">
          <div className="student-tools-title">학생 명렬</div>
          <button className="secondary full" onClick={downloadTemplate}>엑셀 양식 다운로드</button>
          <button className="primary full" onClick={() => fileInputRef.current?.click()}>엑셀 업로드</button>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            hidden
            onChange={handleExcelUpload}
          />
          <div className={`student-status ${students.length ? "loaded" : ""}`}>
            {students.length ? `${students.length}명 불러옴` : "업로드된 학생 없음"}
          </div>
          <p className="privacy-note">학생 정보는 서버에 저장하지 않고 현재 브라우저에서만 사용합니다.</p>
        </div>
      </aside>

      <main className="main">
        {page === "seats" ? (
          <>
            <header className="page-header">
              <div>
                <h1>자리 바꾸기</h1>
                <p>교실 구조를 맞춘 뒤 고정 학생은 잠그고 나머지 자리를 섞으세요.</p>
              </div>
              <button className="secondary" onClick={() => setSettingsOpen((v) => !v)}>
                ⚙️ 자리 설정
              </button>
            </header>

            {settingsOpen && (
              <section className="settings-panel">
                <div className="setting-field">
                  <label>분단 수</label>
                  <div className="stepper">
                    <button onClick={() => updateSeatConfig("sections", Math.max(1, seatConfig.sections - 1))}>−</button>
                    <strong>{seatConfig.sections}</strong>
                    <button onClick={() => updateSeatConfig("sections", Math.min(6, seatConfig.sections + 1))}>＋</button>
                  </div>
                </div>
                <div className="setting-field">
                  <label>줄 수</label>
                  <div className="stepper">
                    <button onClick={() => updateSeatConfig("rows", Math.max(1, seatConfig.rows - 1))}>−</button>
                    <strong>{seatConfig.rows}</strong>
                    <button onClick={() => updateSeatConfig("rows", Math.min(10, seatConfig.rows + 1))}>＋</button>
                  </div>
                </div>
                <div className="setting-field">
                  <label>자리 형태</label>
                  <select value={seatConfig.seatsPerDesk} onChange={(e) => updateSeatConfig("seatsPerDesk", Number(e.target.value))}>
                    <option value={2}>짝 자리 (2명)</option>
                    <option value={1}>개별 자리 (1명)</option>
                  </select>
                </div>
                <div className="setting-field">
                  <label>성별 배치</label>
                  <select value={seatConfig.genderRule} onChange={(e) => updateSeatConfig("genderRule", e.target.value)}>
                    <option value="ignore">성별 무관</option>
                    <option value="same">같은 성별끼리 짝</option>
                    <option value="mixed">남녀 짝</option>
                  </select>
                </div>
                <div className="capacity">
                  총 {seatConfig.sections * seatConfig.rows * seatConfig.seatsPerDesk}자리
                </div>
              </section>
            )}

            <section className="seat-card">
              <div className="board">칠 판</div>

              <div
                className="seat-grid"
                style={{ gridTemplateColumns: `repeat(${seatConfig.sections}, minmax(190px, 1fr))` }}
              >
                {Array.from({ length: seatConfig.sections }, (_, sectionIndex) => {
                  const section = sectionIndex + 1;
                  return (
                    <div className="section" key={section}>
                      <div className="section-title">{section}분단</div>
                      {Array.from({ length: seatConfig.rows }, (_, rowIndex) => {
                        const row = rowIndex + 1;
                        return (
                          <div
                            className={`desk ${seatConfig.seatsPerDesk === 1 ? "single" : ""}`}
                            key={`${section}-${row}`}
                          >
                            {Array.from({ length: seatConfig.seatsPerDesk }, (_, posIndex) => {
                              const pos = posIndex + 1;
                              const seatId = makeSeatId(section, row, pos);
                              const student = studentById[seatMap[seatId]];
                              const locked = lockedSeats.has(seatId);
                              return (
                                <div
                                  key={seatId}
                                  className={`seat ${student ? "occupied" : ""} ${selectedSeat === seatId ? "selected" : ""}`}
                                  onClick={() => handleSeatClick(seatId)}
                                  title={student ? "다른 학생을 연속으로 클릭하면 자리가 서로 바뀝니다." : "빈자리"}
                                >
                                  <span className="row-badge">{row}</span>
                                  {student ? (
                                    <>
                                      <button
                                        className={`lock ${locked ? "locked" : ""}`}
                                        onClick={(e) => {
                                          e.stopPropagation();
                                          toggleLock(seatId);
                                        }}
                                        aria-label="자리 고정"
                                      >
                                        {locked ? "🔒" : "🔓"}
                                      </button>
                                      <strong>{student.name}</strong>
                                      <small>{student.number ? `${student.number}번` : ""}{student.gender ? ` · ${student.gender}` : ""}</small>
                                    </>
                                  ) : (
                                    <span className="empty">빈자리</span>
                                  )}
                                </div>
                              );
                            })}
                          </div>
                        );
                      })}
                    </div>
                  );
                })}
              </div>

              <div className="seat-actions">
                <div className="help-text">
                  {selectedSeat
                    ? "바꿀 학생을 한 명 더 클릭하세요."
                    : "학생 카드의 자물쇠를 누르면 다음 랜덤 배치에서도 자리가 유지됩니다."}
                </div>
                <div>
                  <button className="secondary" onClick={randomizePartnersOnly}>짝만 바꾸기</button>
                  <button className="primary" onClick={randomizeSeats}>전체 자리 섞기</button>
                </div>
              </div>
            </section>
          </>
        ) : (
          <>
            <header className="page-header">
              <div>
                <h1>역할 정하기</h1>
                <p>매일 역할은 같은 학생이 매일 담당하고, 특정 요일 역할은 요일마다 따로 배정합니다.</p>
              </div>
              <div className="role-header-actions">
                <button className="secondary" onClick={downloadRoleTemplate}>역할 엑셀 양식</button>
                <button className="secondary" onClick={() => roleFileInputRef.current?.click()}>역할 엑셀 업로드</button>
                <input
                  ref={roleFileInputRef}
                  type="file"
                  accept=".xlsx,.xls"
                  hidden
                  onChange={handleRoleExcelUpload}
                />
                <button className="primary" onClick={randomizeRoles}>랜덤 역할 배정</button>
              </div>
            </header>

            <section className="role-editor">
              <div className="role-editor-head">
                <strong>역할 설정</strong>
                <button className="secondary" onClick={addRole}>＋ 역할 추가</button>
              </div>

              <div className="role-list">
                {roles.map((role) => (
                  <div className="role-row" key={role.id}>
                    <div>
                      <label>역할명</label>
                      <input
                        value={role.name}
                        placeholder="예: 교실 쓸기"
                        onChange={(e) => updateRole(role.id, { name: e.target.value })}
                      />
                    </div>
                    <div>
                      <label>설명</label>
                      <input
                        value={role.description}
                        placeholder="예: 1분단 창가쪽"
                        onChange={(e) => updateRole(role.id, { description: e.target.value })}
                      />
                    </div>
                    <div className="count-field">
                      <label>명수</label>
                      <input
                        type="number"
                        min="1"
                        max="10"
                        value={role.count}
                        onChange={(e) => updateRole(role.id, { count: Number(e.target.value) })}
                      />
                    </div>
                    <div className="frequency-field">
                      <label>수행 주기</label>
                      <select
                        value={role.frequency}
                        onChange={(e) => updateRole(role.id, { frequency: e.target.value, days: e.target.value === "daily" ? [] : role.days })}
                      >
                        <option value="daily">매일</option>
                        <option value="days">특정 요일</option>
                      </select>
                      {role.frequency === "days" && (
                        <div className="day-pills">
                          {DAYS.map((day) => (
                            <button
                              key={day}
                              className={role.days.includes(day) ? "active" : ""}
                              onClick={() => toggleRoleDay(role, day)}
                            >
                              {day}
                            </button>
                          ))}
                        </div>
                      )}
                    </div>
                    <button className="delete-role" onClick={() => removeRole(role.id)} aria-label="역할 삭제">×</button>
                  </div>
                ))}
              </div>
            </section>

            <section className="assignment-card">
              <div className="assignment-title">
                <strong>배정 결과</strong>
                <span>{roleAssignments.length ? `${roleAssignments.length}명 배정` : "아직 배정하지 않았습니다."}</span>
              </div>

              {groupedAssignments.length === 0 ? (
                <div className="empty-state">역할을 설정한 뒤 <b>랜덤 역할 배정</b>을 눌러 주세요.</div>
              ) : (
                <div className="assignment-table">
                  <div className="assignment-table-head">
                    <span>역할</span>
                    <span>설명</span>
                    <span>담당</span>
                  </div>
                  {groupedAssignments.map(({ role, items }) => (
                    <div className="assignment-row" key={role.id}>
                      <div className="assignment-role-name">{role.name}</div>
                      <div className="assignment-role-description">{role.description || "—"}</div>
                      <div className="assignment-inline-list">
                        {items.map((item) => (
                          <div className="assignment-inline-item" key={item.slotId}>
                            <span className="day-label">{item.dayLabel}</span>
                            <select
                              value={item.studentId}
                              onChange={(e) => setAssignmentStudent(item.slotId, e.target.value)}
                            >
                              {students.map((student) => (
                                <option key={student.id} value={student.id}>
                                  {student.number ? `${student.number}번 ` : ""}{student.name}
                                </option>
                              ))}
                            </select>
                          </div>
                        ))}
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </section>
          </>
        )}
      </main>
    </div>
  );
}

export default App;
