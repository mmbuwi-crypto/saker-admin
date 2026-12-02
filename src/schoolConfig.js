// ─────────────────────────────────────────────────────────────────────────────────────────────
//  SCHOOL SET-UP: the only text a new school needs to change (plus schoolLogo.js and supabase.js).
//  Everything on the app, report cards, fee sheets, ID cards and exports reads from here.
// ─────────────────────────────────────────────────────────────────────────────────────────────
export const SCHOOL = {
  name:        "Saker Baptist Comprehensive College Bawe",
  nameUpper:   "SAKER BAPTIST COMPREHENSIVE COLLEGE BAWE",
  short:       "SBCC Bawe",                       // short name used in messages and picture descriptions
  code:        "SBCC",                            // start of every Matricule (SBCC01001) and of exported file names
  place:       "NGEPTANG · NONI",                 // town line under the school name
  placeRegion: "NGEPTANG · NONI · NW REGION",     // town and region line on printed sheets
  motto:       "Quality, Discipline, and Excellence education",
  // Times of the school day, used by the Timetable page. Edit to match the school.
  periods: [
    { label:"1", time:"07:30 - 08:20" }, { label:"2", time:"08:20 - 09:10" }, { label:"3", time:"09:10 - 10:00" },
    { label:"Break", time:"10:00 - 10:30", isBreak:true },
    { label:"4", time:"10:30 - 11:20" }, { label:"5", time:"11:20 - 12:10" }, { label:"6", time:"12:10 - 13:00" },
    { label:"Lunch", time:"13:00 - 13:45", isBreak:true },
    { label:"7", time:"13:45 - 14:35" }, { label:"8", time:"14:35 - 15:25" },
  ],
};
