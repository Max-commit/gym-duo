// Дані, імпортовані з таблиці workout_test.xlsx (аркуш "Full program").
// Кожен запис логу: d = індекс дня, MIRA/ULAHA = 3 підходи [вага, повторення] або null.
window.SEED = {
  days: [
    { date: "2026-09-08", type: "Full body" },
    { date: "2026-09-10", type: "Upper body" },
    { date: "2026-09-30", type: "Lower body" },
    { date: "2026-10-02", type: "Upper body" },
    { date: "2026-10-09", type: "Full body" },
    { date: "2026-10-21", type: "Lower body" },
    { date: "2026-11-03", type: "Upper body" },
    { date: "2026-11-06", type: "Full body" },
    { date: "2026-11-11", type: "Full body" },
    { date: "2026-11-19", type: "Lower body" },
    { date: "2026-11-04", type: "Upper body" }
  ],
  ex: [
    { name: "Тяга верхнього блока до грудей", en: "Lat Pulldown", section: "upper", reps: [10, 12], machines: [
      { name: "Lat Pulldown Machine", log: [
        { d: 0, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[20,12],[20,12],[20,12]] },
        { d: 1, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[20,12],[20,12],[20,12]] },
        { d: 3, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[20,12],[20,12],[20,12]] },
        { d: 4, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[34,12],[34,12],[34,12]] },
        { d: 6, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[34,12],[34,12],[34,12]] },
        { d: 7, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[43,12],[43,12],[43,12]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[43,12],[43,12],[43,12]] } ] },
      { name: "Cable Station Lat Pulldown", log: [] },
      { name: "Cable Station V-Bar", log: [] },
      { name: "Iso-Lateral Lat Pulldown", log: [] } ] },
    { name: "Жим від грудей", en: "Chest Press", section: "upper", reps: [10, 12], machines: [
      { name: "Chest Press Machine", log: [
        { d: 0, MIRA: [[5,10],[5,10],[5,10]], ULAHA: [[5,10],[5,10],[5,10]] },
        { d: 1, MIRA: [[5,10],[5,10],[5,10]], ULAHA: [[5,10],[5,10],[5,10]] },
        { d: 3, MIRA: [[5,10],[5,10],[5,10]], ULAHA: [[5,10],[5,10],[5,10]] },
        { d: 4, MIRA: [[5,10],[5,10],[5,12]], ULAHA: [[5,10],[5,10],[5,12]] },
        { d: 6, MIRA: [[5,12],[5,12],[5,12]], ULAHA: [[5,12],[5,12],[5,12]] },
        { d: 7, MIRA: [[5,12],[5,12],[5,12]], ULAHA: [[5,12],[10,10],[10,10]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[10,12],[10,12],[10,12]] } ] },
      { name: "Plate-Loaded", log: [] } ] },
    { name: "Горизонтальна тяга", en: "Seated Cable Row", section: "upper", reps: [10, 12], machines: [
      { name: "Seated Cable Row", log: [] },
      { name: "Hammer Row", log: [
        { d: 6, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[25,12],[30,12],[30,12]] } ] } ] },
    { name: "Жим плечима", en: "Shoulder Press", section: "upper", reps: [10, 12], machines: [
      { name: "Shoulder Press Machine", log: [
        { d: 0, MIRA: [[5,12],[5,12],[5,12]], ULAHA: [[5,12],[5,12],[5,12]] },
        { d: 1, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[10,12],[10,12],[10,12]] },
        { d: 3, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[10,12],[10,12],[10,12]] },
        { d: 4, MIRA: [[14,12],[14,12],[14,12]], ULAHA: [[14,12],[14,12],[14,12]] },
        { d: 6, MIRA: [[14,12],[14,12],[14,12]], ULAHA: [[14,12],[14,10],[14,10]] },
        { d: 7, MIRA: [[14,12],[14,12],[14,12]], ULAHA: [[14,12],[14,10],[14,10]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[14,10],[20,6],[14,11]] } ] },
      { name: "Smith Machine", log: [] },
      { name: "Hammer Strength Press", log: [] } ] },
    { name: "Розведення рук у тренажері (грудні)", en: "Pec Deck", section: "upper", reps: [10, 12], machines: [
      { name: "Pec Deck Machine", log: [] } ] },
    { name: "Зворотний метелик (задня дельта)", en: "Reverse Pec Deck", section: "upper", reps: [10, 12], machines: [
      { name: "Reverse Pec Deck Machine", log: [] },
      { name: "Cable Station", log: [] } ] },
    { name: "Розгинання рук на трицепс у тренажері", en: "Triceps Extension", section: "upper", reps: [10, 12], machines: [
      { name: "Seated Triceps Extension Machine", log: [
        { d: 1, MIRA: [[9,12],[9,12],[9,12]], ULAHA: [[9,12],[9,12],[9,12]] },
        { d: 3, MIRA: [[9,12],[9,12],[9,12]], ULAHA: [[9,12],[9,12],[9,12]] },
        { d: 6, MIRA: [[9,12],[9,12],[9,12]], ULAHA: [[14,12],[14,12],[14,12]] } ] },
      { name: "Cable Pushdown Station Rope", log: [] } ] },
    { name: "Згинання рук на біцепс у тренажері", en: "Biceps Curl", section: "upper", reps: [10, 12], machines: [
      { name: "Seated Biceps Curl Machine", log: [] },
      { name: "Cable", log: [] } ] },
    { name: "Жим ногами", en: "Leg Press", section: "lower", reps: [10, 12], machines: [
      { name: "Seated Horizontal Leg Press Machine", log: [
        { d: 0, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[25,12],[25,12],[25,12]] },
        { d: 2, MIRA: [[30,12],[30,12],[30,12]], ULAHA: [[30,12],[30,12],[30,12]] },
        { d: 4, MIRA: [[40,12],[40,12],[40,12]], ULAHA: [[40,12],[40,12],[40,12]] },
        { d: 5, MIRA: [[40,12],[40,12],[40,12]], ULAHA: [[40,12],[40,12],[40,12]] },
        { d: 8, MIRA: [[40,12],[30,12],[30,12]], ULAHA: [[40,12],[50,12],[50,12]] },
        { d: 9, MIRA: [[40,12],[40,12],[40,12]], ULAHA: [[40,12],[50,12],[50,12]] } ] },
      { name: "45-Degree Sled Leg Press Machine", log: [] } ] },
    { name: "Сідничний міст у тренажері", en: "Machine Hip Thrust", section: "lower", reps: [10, 12], machines: [
      { name: "Plate-Loaded Hip Thrust", log: [
        { d: 2, MIRA: [null,null,null], ULAHA: [[null,12],[null,12],[null,12]] },
        { d: 7, MIRA: [null,null,null], ULAHA: [[15,12],[15,12],[15,12]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[15,12],[15,12],[15,10]] },
        { d: 9, MIRA: [[0,10],[0,10],null], ULAHA: [[15,12],[15,12],[15,10]] } ] },
      { name: "Smith Machine", log: [] } ] },
    { name: "Гак-присід", en: "Hack Squat", section: "lower", reps: [10, 12], machines: [
      { name: "Horizontal", log: [
        { d: 2, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [null,null,null] },
        { d: 5, MIRA: [[40,12],[40,12],[60,12]], ULAHA: [[40,12],[40,12],[40,12]] },
        { d: 7, MIRA: [null,null,null], ULAHA: [[60,12],[80,12],[80,12]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[60,12],[80,12],[80,12]] } ] },
      { name: "45-degree sled", log: [] },
      { name: "Smith Machine", log: [] },
      { name: "Reverse Hack Squat", log: [] } ] },
    { name: "Румунська тяга", en: "Romanian Deadlift", section: "lower", reps: [10, 12], machines: [
      { name: "Гантелі", log: [] } ] },
    { name: "Розгинання ніг", en: "Leg Extension", section: "lower", reps: [10, 12], machines: [
      { name: "Seated Leg Extension", log: [
        { d: 0, MIRA: [[16,12],[16,12],[16,12]], ULAHA: [[16,12],[16,12],[16,12]] },
        { d: 2, MIRA: [[16,12],[16,12],[16,12]], ULAHA: [[16,12],[16,12],[16,12]] },
        { d: 5, MIRA: [[16,12],[16,12],[16,12]], ULAHA: [[16,12],[16,12],[16,12]] },
        { d: 6, MIRA: [[16,12],[16,12],[16,12]], ULAHA: [[16,12],[16,12],[16,12]] },
        { d: 7, MIRA: [[16,12],[16,12],[16,12]], ULAHA: [null,null,null] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[16,12],[16,12],[16,12]] },
        { d: 9, MIRA: [[16,12],[16,12],[16,12]], ULAHA: [null,null,null] } ] } ] },
    { name: "Згинання ніг", en: "Leg Curl", section: "lower", reps: [12, 15], machines: [
      { name: "Seated Leg Curl", log: [
        { d: 0, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[20,12],[20,12],[20,12]] },
        { d: 2, MIRA: [[20,15],[20,15],[20,15]], ULAHA: [[20,15],[20,15],[20,15]] },
        { d: 4, MIRA: [[20,15],[25,15],[25,15]], ULAHA: [[20,15],[32,15],[32,15]] },
        { d: 5, MIRA: [[20,15],[20,15],[20,15]], ULAHA: [[32,15],[32,15],[32,15]] },
        { d: 7, MIRA: [[25,15],[25,15],[25,15]], ULAHA: [[32,15],[39,15],[39,15]] },
        { d: 8, MIRA: [[25,12],[25,12],[25,12]], ULAHA: [[32,15],[39,15],[39,15]] },
        { d: 9, MIRA: [[25,15],[25,15],[25,15]], ULAHA: [[39,15],[39,15],[39,15]] } ] },
      { name: "Lying Leg Curl", log: [
        { d: 8, MIRA: [null,null,null], ULAHA: [[18,12],[18,10],[18,10]] } ] } ] },
    { name: "Відведення стегон", en: "Hip Abduction", section: "lower", reps: [12, 15], machines: [
      { name: "Seated Hip Abductor", log: [
        { d: 0, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[20,12],[20,12],[20,12]] },
        { d: 2, MIRA: [[10,12],[10,12],[10,12]], ULAHA: [[20,12],[20,12],[20,12]] },
        { d: 4, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[30,12],[30,12],[30,12]] },
        { d: 5, MIRA: [[25,12],[32,12],[32,12]], ULAHA: [[32,12],[32,12],[32,12]] },
        { d: 7, MIRA: [[32,12],[32,12],null], ULAHA: [[38,15],[38,15],[40,12]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[38,15],[38,15],[38,15]] },
        { d: 9, MIRA: [[32,12],[32,12],[32,12]], ULAHA: [[38,20],[38,20],[38,15]] } ] },
      { name: "Cable Abduction", log: [] } ] },
    { name: "Приведення стегон у тренажері", en: "Hip Adduction Machine", section: "lower", reps: [12, 15], machines: [
      { name: "Seated Hip Adduction", log: [
        { d: 2, MIRA: [[20,12],[20,12],[20,12]], ULAHA: [[25,12],[25,12],[25,12]] },
        { d: 5, MIRA: [[20,12],[25,12],[25,12]], ULAHA: [[25,15],[30,15],[30,15]] },
        { d: 8, MIRA: [null,null,null], ULAHA: [[30,15],[30,15],[30,15]] },
        { d: 9, MIRA: [[15,12],[20,12],[20,12]], ULAHA: [[30,15],[30,20],[30,15]] } ] },
      { name: "Standing Cable Adduction", log: [] } ] },
    { name: "Підйоми на носки в тренажері", en: "Calf Raise", section: "lower", reps: [12, 15], machines: [
      { name: "Seated Calf Raise Machine", log: [] } ] },
    { name: "Скручування в тренажері", en: "Ab Crunch", section: "abs", reps: [15, 25], machines: [
      { name: "Seated Ab Machine", log: [
        { d: 8, MIRA: [null,null,null], ULAHA: [[15,15],[15,25],null] } ] },
      { name: "Plate-Loaded", log: [
        { d: 0, MIRA: [[0,15],[0,15],[0,15]], ULAHA: [[0,20],[0,20],[0,20]] },
        { d: 1, MIRA: [[0,15],[0,15],[0,15]], ULAHA: [[0,20],[0,20],[0,20]] },
        { d: 3, MIRA: [[0,15],[0,15],[0,15]], ULAHA: [[0,20],[0,20],[0,20]] },
        { d: 4, MIRA: [[0,12],[0,12],[0,12]], ULAHA: [[0,25],[0,25],[0,25]] },
        { d: 6, MIRA: [[0,12],[0,12],[null,12]], ULAHA: [[0,25],[0,25],[0,25]] },
        { d: 7, MIRA: [[0,12],[0,12],[null,12]], ULAHA: [[0,20],[0,20],[0,20]] } ] } ] }
  ]
};
