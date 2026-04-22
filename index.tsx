import React, { useState, useEffect, useMemo, useRef } from "react";
import { createRoot } from "react-dom/client";
import { GoogleGenAI, Type } from "@google/genai";
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ImageRun, AlignmentType, HeadingLevel, VerticalAlign, Header, Footer, ShadingType } from "docx";
import FileSaver from "file-saver";

// --- Configuration & Types ---

const GRADES = [
  { id: "1AP", label: "1st Year Primary (1AP)" },
  { id: "2AP", label: "2nd Year Primary (2AP)" },
  { id: "3AP", label: "3rd Year Primary (3AP)" },
  { id: "4AP", label: "4th Year Primary (4AP)" },
  { id: "5AP", label: "5th Year Primary (5AP)" },
  { id: "1AM", label: "1st Year Middle (1AM)" },
  { id: "2AM", label: "2nd Year Middle (2AM)" },
  { id: "3AM", label: "3rd Year Middle (3AM)" },
  { id: "4AM", label: "4th Year Middle (4AM)" },
];

const SUBJECTS = {
  "1AP": ["Arabic", "Mathematics", "Islamic Education", "Civic Education", "Scientific & Tech Education", "Art & Music"],
  "2AP": ["Arabic", "Mathematics", "Islamic Education", "Civic Education", "Scientific & Tech Education", "Art & Music"],
  "3AP": ["Arabic", "Mathematics", "French", "English", "Islamic Education", "Civic Education", "History", "Geography", "Scientific & Tech Education"],
  "4AP": ["Arabic", "Mathematics", "French", "English", "Tamazight", "Islamic Education", "Civic Education", "History", "Geography", "Scientific & Tech Education"],
  "5AP": ["Arabic", "Mathematics", "French", "English", "Tamazight", "Islamic Education", "Civic Education", "History", "Geography", "Scientific & Tech Education"],
  "1AM": ["Arabic", "Mathematics", "French", "English", "Physical Sciences", "Natural Sciences", "Islamic Education", "Civic Education", "History", "Geography", "Computer Science", "Art", "Music"],
  "2AM": ["Arabic", "Mathematics", "French", "English", "Physical Sciences", "Natural Sciences", "Islamic Education", "Civic Education", "History", "Geography", "Computer Science", "Art", "Music"],
  "3AM": ["Arabic", "Mathematics", "French", "English", "Physical Sciences", "Natural Sciences", "Islamic Education", "Civic Education", "History", "Geography", "Computer Science", "Art", "Music"],
  "4AM": ["Arabic", "Mathematics", "French", "English", "Physical Sciences", "Natural Sciences", "Islamic Education", "Civic Education", "History", "Geography", "Computer Science", "Art", "Music", "Tamazight"],
};

// Detailed Algerian Second Generation (2G) Curriculum Data
const CURRICULUM_DATA: Record<string, Record<string, string[]>> = {
  "1AP": {
    "Arabic": ["Pre-reading: Auditory discrimination", "Letters Group 1: Mim, Ba, Ra, Lam", "Letters Group 2: Ta, Dal, Ayn, Ha", "Vocabulary: Family, School", "Expression: Greetings"],
    "Mathematics": ["Numbers 0-9", "Numbers 10-99", "Space: Top/Bottom/Right/Left", "Comparison: More/Less/Equal", "Shapes: Square/Triangle", "Addition to 20"],
    "Islamic Education": ["Surah Al-Fatiha", "Surah Al-Nas", "Surah Al-Ikhlas", "The Shahada", "Basmalah & Hamdalah", "Truthfulness"],
    "Civic Education": ["My Identity", "The National Flag", "The National Anthem (Verse 1)", "Respecting Rules"],
    "Scientific & Tech Education": ["The 5 Senses", "Movement (Run/Jump)", "Nutrition (Plant/Animal)", "Breathing", "Hygiene"],
    "Art & Music": ["Drawing Lines", "Primary Colors", "National Anthem Listening", "Imitating Sounds", "Cutting/Pasting"]
  },
  "2AP": {
    "Arabic": ["Decoding Tanween", "Sun & Moon Letters", "Taa Marbouta/Maftouha", "Demonstrative Pronouns", "Describing a game", "Copying sentences"],
    "Mathematics": ["Numbers to 999", "Addition with Carrying", "Subtraction", "Intro to Multiplication", "Right Angle/Square/Rectangle", "Mass (kg/g) & Length (m/cm)"],
    "Islamic Education": ["Surah Al-Asr", "Surah Al-Kawthar", "Surah Al-Ma'un", "5 Pillars of Islam", "Prayer (Rak'as)", "Wudu Steps", "Honesty"],
    "Civic Education": ["Right to Education", "Hygiene", "Solidarity", "Water Preservation"],
    "Scientific & Tech Education": ["Plant Growth", "Herbivores/Carnivores", "Solid vs Liquid", "Calendar", "Sinking/Floating"],
    "Art & Music": ["Geometric Shapes in Art", "Secondary Colors", "Singing National Anthem", "Rhythm", "Patterns"]
  },
  "3AP": {
    "Arabic": ["Word Types (Noun/Verb/Particle)", "Verbal Sentence", "Nominal Sentence", "Past Tense (Madi)", "Open Taa in Verbs", "Nature Vocabulary"],
    "Mathematics": ["Numbers to 99,999", "Addition/Subtraction with borrowing", "Multiplication Tables 1-9", "Parallel/Perpendicular Lines", "Lengths (m/dm/cm/mm)", "Capacity (L/cL)", "Mass (kg/g)"],
    "French": ["Projet 1: Vive l'école!", "Projet 2: En famille", "Projet 3: Tu connais les animaux?", "Phonemes: a/i/m/n/t/d", "Cursive Writing"],
    "English": ["Seq 1: Family & Friends", "Seq 2: School", "Seq 3: Home", "Seq 4: Playtime", "Seq 5: Pets", "Seq 6: Fancy Birthday", "Phonics: /i/, /e/, /æ/"],
    "Scientific & Tech Education": ["Nutrition/Balanced Diet", "Pulse/Heartbeat", "Simple Electric Circuit", "The Balance Scale", "Water Cycle"],
    "History": ["Personal/Social Events", "Past/Present/Future", "Timeline", "Historical Sources"],
    "Geography": ["Cardinal Points", "Map Keys/Scale", "Urban vs Rural", "Services vs Agriculture"],
    "Islamic Education": ["Surah At-Takathur", "Surah Al-Humazah", "Faith in Angels", "Prayer Positions", "Brotherhood"],
    "Civic Education": ["Public/Private Property", "Responsibility in Class", "Hygiene Rules", "Living Together"]
  },
  "4AP": {
    "Arabic": ["Subject & Object", "Adjective & Noun", "Prepositions", "Present Tense/Imperative", "Hamza Writing", "Story Sequencing"],
    "Mathematics": ["Large Numbers (Millions)", "Fractions Intro", "Division Mechanism", "Circle/Triangle", "Symmetry/Solids", "Area Intro"],
    "French": ["Projet 1: C'est notre quartier", "Projet 2: C'est la fête", "Projet 3: A la mer", "Le présent (1st group)", "Le féminin/pluriel"],
    "English": ["Seq 1: Family & Friends (Nationalities)", "Seq 2: School (Directions/Maps)", "Seq 3: Fun Time (Sports)", "Seq 4: Food & Health", "Seq 5: Animals", "Present Simple", "Phonics: /i/ vs /i:/"],
    "Tamazight": ["Tifinagh Alphabet", "Family/School Topics", "Gender (Masc/Fem)", "Numbers 1-10"],
    "Islamic Education": ["Surah Al-Alaq", "Surah At-Tin", "Belief in Books", "Prophet's Youth", "Fasting (Sawm)"],
    "History": ["Prehistory in North Africa", "Numidia Kingdoms", "Roman Occupation", "Islamic Conquest"],
    "Geography": ["Earth/Continents/Oceans", "Algeria's Location", "Relief (Mountains/Plains)", "Resources"],
    "Scientific & Tech Education": ["Digestion", "Breathing System", "Water State Changes", "Conductors/Insulators"],
    "Civic Education": ["Dialogue Rules", "Class Council", "Road Safety", "Media basics"]
  },
  "5AP": {
    "Arabic": [
      "Exam Sample 1: The Environment (Tawasul)",
      "Exam Sample 2: Health & Nutrition",
      "Exam Sample 3: Science & Technology",
      "Exam Sample 4: Citizenship & Solidarity",
      "Grammar: Kana and its Sisters",
      "Grammar: Inna and its Sisters",
      "Grammar: The Five Verbs",
      "Grammar: The Five Nouns",
      "Morphology: The Hamza (Initial, Medial, Final)",
      "Review: General Analysis (I'rab)"
    ],
    "Mathematics": [
      "Exam Sample 1: Term 1 (Large Numbers & Geometry)",
      "Exam Sample 2: Term 2 (Decimals & Fractions)",
      "Exam Sample 3: Term 3 (Percentages & Proportionality)",
      "Focus: Situation of Integration (Problem Solving)",
      "Focus: Geometry (Angles, Triangles, Circle)",
      "Focus: Fractions & Decimal Numbers",
      "Focus: Measurement Conversions (Mass, Capacity, Length)"
    ],
    "French": [
      "Exam Sample 1: Les Animaux (Le Fennec/Le Lion)",
      "Exam Sample 2: Les Métiers (Le Pompier/Le Médecin)",
      "Exam Sample 3: Les Catastrophes Naturelles",
      "Exam Sample 4: La Pollution & L'Environnement",
      "Grammaire: Les types de phrases",
      "Conjugaison: Être/Avoir (Présent, Imparfait, Futur)",
      "Orthographe: Le pluriel en 's', 'x'"
    ],
    "English": [
      "Exam Sample: Jobs and Occupations",
      "Exam Sample: Health and Food",
      "Exam Sample: My City and Directions",
      "Grammar: Present Simple & Continuous",
      "Grammar: Future with 'going to'",
      "Vocabulary: Daily Routine"
    ],
    "Tamazight": ["Reading Tifinagh texts", "Culture & Heritage", "Project: My Region", "Constructing Sentences"],
    "Islamic Education": ["Surah Al-Fajr", "Surah Al-Balad", "Last Day Belief", "Hajj (Pilgrimage)", "Prophet's Migration"],
    "History": ["Ottoman Era in Algeria", "French Colonialism (1830)", "National Resistance", "The Revolution (1954)"],
    "Geography": ["Climate Zones", "Population Distribution", "Economic Development", "Environmental Problems"],
    "Scientific & Tech Education": ["Electricity (Safety)", "Gas Combustion", "Movement Mechanics", "Reproduction in Animals"],
    "Civic Education": ["Citizenship Rights/Duties", "State Institutions", "Elections", "Solidarity"]
  },
  "1AM": {
    "Arabic": ["Literary Texts (Patriotism)", "Grammar: Kana/Inna", "Morphology: Verb Measures", "Expression: Description"],
    "Mathematics": ["Natural/Decimal Numbers", "Angles & Triangles", "Symmetry (Axial)", "Fractions & Operations", "Proportionality"],
    "French": ["Seq 1: Hygiene & Health", "Seq 2: Scientific Progress", "Seq 3: Pollution", "Grammar: Relatives, Passive Voice intro"],
    "English": ["Seq 1: Me & My Friends", "Seq 2: Daily Routine", "Seq 3: Me & My School", "Present Simple", "Frequency Adverbs"],
    "Physical Sciences": ["States of Matter", "Mass & Volume", "Mixtures (Homogeneous/Heterogeneous)", "Water Cycle"],
    "Natural Sciences": ["Green Plant Nutrition", "Human Nutrition", "Respiration", "Excretion"],
    "Islamic Education": ["Surah Al-Buruj", "Surah At-Tariq", "Pillars of Faith", "Ghusl & Tayammum", "Life of Prophet (Mecca)"],
    "Civic Education": ["School Rules", "Rights & Duties", "Diversity & Tolerance"],
    "History": ["Ancient Civilizations", "Prehistory in Maghreb", "Kingdoms of Numidia"],
    "Geography": ["Maps & Scales", "The Earth in Space", "Climate Zones in World/Algeria"],
    "Computer Science": ["Computer Components", "Operating System (Windows)", "Word Processing Basics"],
    "Art": ["Colors (Warm/Cold)", "Drawing Nature", "Perspective Basics"],
    "Music": ["Musical Theory (Staff/Notes)", "National Anthem (History)", "Percussion"]
  },
  "2AM": {
    "Arabic": ["Family & Society", "Grammar: Transitive/Intransitive", "Expression: Narrative"],
    "Mathematics": ["Operations on Decimals", "Symmetry (Central)", "Parallelogram/Trapezoid", "Statistics"],
    "French": ["Seq 1: Fable & Tale", "Seq 2: The Legend", "Seq 3: The Personage", "Past Tenses (Imparfait/Passé Simple)"],
    "English": ["Seq 1: Physical Description", "Seq 2: Shopping & Food", "Seq 3: Health", "Past Simple"],
    "Physical Sciences": ["Chemical Reaction (Intro)", "Molecule & Atom", "Magnetism", "Velocity"],
    "Natural Sciences": ["Living Environment", "Respiration in Animals", "Reproduction in Plants"],
    "Islamic Education": ["Surah Al-Infitar", "Zakat", "Fasting rules", "Prophet's Migration"],
    "Civic Education": ["Social Solidarity", "Associations", "Democracy"],
    "History": ["Islamic State Foundation", "Maghreb Islamic Dynasties"],
    "Geography": ["Population in Asia", "China & Japan (Economy)", "Natural Hazards"],
    "Computer Science": ["Word Processing (Tables/Images)", "PowerPoint Basics"],
    "Art": ["Islamic Art Patterns", "Calligraphy", "Poster Design"],
    "Music": ["Algerian Musical Heritage", "Singing Techniques"]
  },
  "3AM": {
    "Arabic": ["Solidarity/Humanitarian", "Grammar: Exception (Istithna)", "Expression: Report Writing"],
    "Mathematics": ["Powers & Roots", "Thales Theorem", "Trigonometry (Cos)", "Linear Equations"],
    "French": ["Seq 1: The News Item (Fait Divers)", "Seq 2: History Witness", "Seq 3: Heritage", "Passive Voice"],
    "English": ["Seq 1: Me & My Life", "Seq 2: My Memories", "Seq 3: Famous People", "Past Continuous", "Used to"],
    "Physical Sciences": ["Chemical Reaction (Conservation)", "Electric Power", "Light & Color"],
    "Natural Sciences": ["Plate Tectonics", "Earthquakes & Volcanoes", "Landscape Evolution"],
    "Islamic Education": ["Surah Abasa", "Prayer of Traveler", "Prophet's Companions"],
    "Civic Education": ["National Heritage", "Citizenship & Constitution"],
    "History": ["Ottoman Empire", "Ottoman Algeria (Organization)"],
    "Geography": ["Oceania", "Europe (Economy)", "Environment in Europe"],
    "Computer Science": ["Spreadsheet (Excel) Basics", "Algorithms Intro"],
    "Art": ["Miniature Painting", "Design Principles"],
    "Music": ["Andalusian Music", "Musical Instruments"]
  },
  "4AM": {
    "Arabic": ["Social Issues", "Grammar: Number Rules", "Expression: Argumentation"],
    "Mathematics": ["GCD (PGCD)", "Square Roots", "Thales (Reciprocal)", "Trigonometry", "Functions (Linear/Affine)"],
    "French": ["Seq 1: Tourism/Environment", "Seq 2: Racism/Solidarity", "Seq 3: Dreams/Ambitions", "Argumentative Text"],
    "English": ["Seq 1: Landmarks & Figures", "Seq 2: Personality & Ethics", "Seq 3: Citizenship", "Present Perfect", "Passive"],
    "Physical Sciences": ["Ion & Solutions", "Mechanical Interaction", "Optics (Images)"],
    "Natural Sciences": ["Digestion (Enzymes)", "Immunity (Antigens/Antibodies)", "Genetics Intro"],
    "Islamic Education": ["Surah An-Naba", "Fate & Destiny", "Family in Islam", "Hajj"],
    "Civic Education": ["Human Rights", "The Constitution", "Algerian Diplomacy"],
    "History": ["Colonization of Algeria", "National Movement", "Revolution 1954"],
    "Geography": ["Algeria (Physical/Climate)", "Algeria (Economy/Population)"],
    "Computer Science": ["Algorithms & Scratch", "Networks & Internet"],
    "Art": ["Contemporary Art", "Heritage Preservation"],
    "Music": ["Universal Music", "Modern Algerian Music"],
    "Tamazight": ["Text Analysis", "Heritage", "Creative Writing"]
  }
};

const DOC_TYPES = [
  { id: "worksheet", label: "Worksheet / Exercises" },
  { id: "assessment", label: "Assessment / Exam" },
  { id: "copybook", label: "Copybook / Handwriting" },
  { id: "remediation", label: "Remediation / Support" },
  { id: "summary", label: "Lesson Summary" },
];

// --- Logic ---

function isPrimaryLevel(grade: string) {
  return grade.endsWith("AP");
}

// --- Components ---

const ThemeDecorations = ({ isPrimary }: { isPrimary: boolean }) => {
  if (!isPrimary) return null;
  return (
    <div className="absolute top-0 left-0 w-full h-full overflow-hidden pointer-events-none z-0 opacity-20">
      {/* Sun */}
      <svg className="absolute top-4 right-4 w-16 h-16 text-yellow-400 animate-spin-slow" fill="currentColor" viewBox="0 0 20 20">
        <path fillRule="evenodd" d="M10 2a1 1 0 011 1v1a1 1 0 11-2 0V3a1 1 0 011-1zm4 8a4 4 0 11-8 0 4 4 0 018 0zm-.464 4.95l.707.707a1 1 0 001.414-1.414l-.707-.707a1 1 0 00-1.414 1.414zm2.12-10.607a1 1 0 010 1.414l-.706.707a1 1 0 11-1.414-1.414l.707-.707a1 1 0 011.414 0zM17 11a1 1 0 100-2h-1a1 1 0 100 2h1zm-7 4a1 1 0 011 1v1a1 1 0 11-2 0v-1a1 1 0 011-1zM5.05 6.464A1 1 0 106.465 5.05l-.708-.707a1 1 0 00-1.414 1.414l.707.707zm1.414 8.486l-.707.707a1 1 0 01-1.414-1.414l.707-.707a1 1 0 011.414 1.414zM4 11a1 1 0 100-2H3a1 1 0 000 2h1z" clipRule="evenodd" />
      </svg>
      {/* Cloud */}
      <svg className="absolute top-8 left-10 w-20 h-12 text-blue-300" fill="currentColor" viewBox="0 0 20 20">
        <path d="M5.5 16a3.5 3.5 0 01-.369-6.98 4 4 0 117.753-1.977A4.5 4.5 0 1113.5 16h-8z" />
      </svg>
      {/* Star */}
      <svg className="absolute bottom-10 right-20 w-10 h-10 text-yellow-500" fill="currentColor" viewBox="0 0 20 20">
        <path d="M9.049 2.927c.3-.921 1.603-.921 1.902 0l1.07 3.292a1 1 0 00.95.69h3.462c.969 0 1.371 1.24.588 1.81l-2.8 2.034a1 1 0 00-.364 1.118l1.07 3.292c.3.921-.755 1.688-1.54 1.118l-2.8-2.034a1 1 0 00-1.175 0l-2.8 2.034c-.784.57-1.838-.197-1.539-1.118l1.07-3.292a1 1 0 00-.364-1.118L2.98 8.72c-.783-.57-.38-1.81.588-1.81h3.461a1 1 0 00.951-.69l1.07-3.292z" />
      </svg>
    </div>
  );
};

function MatchingSection({ content }: { content: string[] }) {
  const items = useMemo(() => {
    return content.map(line => {
      const parts = line.split(/->|:|--/);
      return { left: parts[0]?.trim() || "", right: parts[1]?.trim() || "" };
    }).filter(x => x.left && x.right);
  }, [content]);

  // Deterministic shuffle for the right side
  const rightItems = useMemo(() => {
    return [...items].sort((a, b) => a.right.localeCompare(b.right));
  }, [items]);

  return (
    <div className="grid grid-cols-2 gap-8 my-4">
      <div className="flex flex-col gap-4">
        {items.map((item, idx) => (
          <div key={`L-${idx}`} className="flex justify-between items-center p-3 bg-gray-50 rounded border border-gray-200 h-14">
            <span>{item.left}</span>
            <div className="w-3 h-3 rounded-full bg-gray-400"></div>
          </div>
        ))}
      </div>
      <div className="flex flex-col gap-4">
        {rightItems.map((item, idx) => (
          <div key={`R-${idx}`} className="flex justify-between items-center p-3 bg-gray-50 rounded border border-gray-200 h-14">
            <div className="w-3 h-3 rounded-full bg-gray-400"></div>
            <span>{item.right}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

function DocumentView({ result, grade, subject, layout, isCompact }: { result: any, grade: string, subject: string, layout: string, isCompact?: boolean }) {
  const isPrimary = isPrimaryLevel(grade);
  const fontClass = isPrimary ? "font-comic" : "font-sans";
  const headerClass = isPrimary ? "text-blue-600" : "text-gray-900";
  const borderClass = isPrimary ? "border-dashed border-blue-300 rounded-xl" : "border-gray-200 rounded";

  return (
    <div className={`relative ${fontClass} ${isCompact ? 'text-xs' : ''}`}>
      <ThemeDecorations isPrimary={isPrimary} />
      
      {/* Header Table for Print Repetition */}
      <table className="w-full">
        <thead>
          <tr>
            <td>
              <div className="flex justify-between items-start border-b-2 border-dzGreen pb-4 mb-6 relative z-10">
                <div className="flex flex-col">
                  <span className="text-xs text-gray-500 uppercase tracking-widest">People's Democratic Republic of Algeria</span>
                  <span className="text-sm text-gray-600 font-bold">Ministry of National Education</span>
                </div>
                <div className="text-right">
                  <div className={`font-bold text-xl ${isPrimary ? 'text-dzRed' : 'text-dzGreen'}`}>{grade}</div>
                  <div className="text-sm text-gray-500">{subject}</div>
                  <div className="text-xs text-gray-400 mt-1">2025/2026</div>
                </div>
              </div>
              <div className="text-center mb-8 relative z-10">
                <h1 className={`text-2xl font-bold mb-2 ${headerClass}`}>{result.title}</h1>
                <h2 className="text-lg text-gray-600 font-light">{result.subtitle}</h2>
              </div>
            </td>
          </tr>
        </thead>
        
        <tbody>
          <tr>
            <td>
              <div className="space-y-6 relative z-10">
                {result.sections?.map((section: any, idx: number) => (
                  <div key={idx} className={`break-inside-avoid p-4 ${section.type !== 'text' ? `bg-white border-2 ${borderClass}` : ''}`}>
                    <div className="flex justify-between items-center mb-3">
                      {section.heading && (
                        <h3 className={`text-lg font-bold ${isPrimary ? 'text-blue-700' : 'text-dzGreen'}`}>
                          {section.heading}
                        </h3>
                      )}
                      {section.points && (
                        <span className="font-bold text-gray-400 text-sm bg-gray-100 px-2 py-1 rounded">
                          {section.points} pts
                        </span>
                      )}
                    </div>

                    {/* Fallback for missing content */}
                    {(!section.content || section.content.length === 0) && !section.imageUrl && (
                      <div className="text-red-400 text-sm italic border border-red-200 bg-red-50 p-2 rounded">
                        Content missing for this section.
                      </div>
                    )}

                    {section.type === "text" && (
                      <div className="prose max-w-none text-gray-800 leading-relaxed text-justify">
                        {section.content?.map((text: string, i: number) => (
                          <p key={i} className="mb-2">{text}</p>
                        ))}
                      </div>
                    )}

                    {section.type === "image" && (
                      <div className="flex justify-center my-4">
                        {section.error ? (
                          <div className="w-full h-32 bg-gray-100 flex items-center justify-center text-gray-400 italic rounded">
                            Image generation unavailable
                          </div>
                        ) : section.imageUrl ? (
                          <img src={section.imageUrl} alt="Generated content" className="max-h-64 rounded shadow-sm border-4 border-white" />
                        ) : (
                          <div className="w-full h-32 bg-gray-50 flex items-center justify-center text-gray-400 animate-pulse rounded">
                            Generating visualization...
                          </div>
                        )}
                      </div>
                    )}

                    {section.type === "questions" && (
                      <div className="space-y-3">
                        {section.content?.map((q: string, i: number) => (
                          <div key={i} className="flex gap-3">
                            <span className={`flex-shrink-0 w-6 h-6 flex items-center justify-center rounded-full text-white text-xs font-bold ${isPrimary ? 'bg-orange-400' : 'bg-dzGreen'}`}>
                              {i + 1}
                            </span>
                            <div className="w-full">
                              <p className="font-medium mb-1">{q}</p>
                              <div className={`h-8 border-b ${isPrimary ? 'border-blue-200 border-dashed' : 'border-gray-300 border-dotted'} w-full`}></div>
                            </div>
                          </div>
                        ))}
                      </div>
                    )}

                    {section.type === "matching" && (
                      <MatchingSection content={section.content || []} />
                    )}

                    {section.type === "table" && (
                      <div className="overflow-x-auto">
                        <table className="w-full border-collapse text-sm">
                          <thead>
                            <tr>
                              {section.headers?.map((h: string, i: number) => (
                                <th key={i} className={`border p-2 ${isPrimary ? 'bg-blue-100 border-blue-200 text-blue-800' : 'bg-gray-100 border-gray-300 text-gray-700'}`}>
                                  {h}
                                </th>
                              ))}
                            </tr>
                          </thead>
                          <tbody>
                            {section.rows?.map((row: string[], i: number) => (
                              <tr key={i} className={i % 2 === 0 ? 'bg-white' : (isPrimary ? 'bg-blue-50' : 'bg-gray-50')}>
                                {row.map((cell: string, j: number) => (
                                  <td key={j} className={`border p-2 ${isPrimary ? 'border-blue-100' : 'border-gray-200'}`}>{cell}</td>
                                ))}
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}

                    {section.type === "handwriting" && (
                      <div className="space-y-6">
                        {section.content?.map((text: string, i: number) => (
                          <div key={i} className="w-full">
                            <div className={`text-3xl mb-2 tracking-wide text-gray-800 px-[50px] ${result.direction === 'ltr' ? (grade === '3AP' ? 'font-script' : 'font-handwriting') : 'font-arabic'}`}>
                              {text}
                            </div>
                            <div className={`w-full h-32 border rounded overflow-hidden relative ${isPrimary ? 'border-blue-200' : 'border-gray-200'} ${result.direction === 'ltr' ? 'seyes-lines' : 'standard-lines'}`}>
                            </div>
                          </div>
                        ))}
                        {(!section.content || section.content.length === 0) && (
                           <div className="text-red-400 text-sm italic">Handwriting models missing.</div>
                        )}
                      </div>
                    )}
                  </div>
                ))}
              </div>
            </td>
          </tr>
        </tbody>

        <tfoot>
          <tr>
            <td>
              <div className="border-t border-gray-300 pt-4 mt-8 flex justify-between text-xs text-gray-400">
                <span>DzEduGen • AI Assistant for Teachers</span>
                <span>Year: 2025/2026</span>
              </div>
            </td>
          </tr>
        </tfoot>
      </table>
    </div>
  );
}

function App() {
  const [grade, setGrade] = useState("3AP");
  const [subject, setSubject] = useState("English");
  const [docType, setDocType] = useState("worksheet");
  
  // Replaced single topic state with custom input + multi-select
  const [customTopic, setCustomTopic] = useState("");
  const [selectedTopics, setSelectedTopics] = useState<string[]>([]);

  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<any>(null);
  const [error, setError] = useState("");
  const [layout, setLayout] = useState("single");
  const [savedDocs, setSavedDocs] = useState<any[]>([]);

  useEffect(() => {
    const saved = localStorage.getItem("dzEduGen_saved");
    if (saved) setSavedDocs(JSON.parse(saved));
  }, []);

  // Clear selections when context changes to prevent confusion
  useEffect(() => {
    setSelectedTopics([]);
    setCustomTopic("");
  }, [grade, subject]);

  // @ts-ignore
  const subjects = SUBJECTS[grade] || [];
  // @ts-ignore
  const topics = CURRICULUM_DATA[grade]?.[subject] || [];

  const toggleTopic = (t: string) => {
    setSelectedTopics(prev => 
      prev.includes(t) ? prev.filter(i => i !== t) : [...prev, t]
    );
  };

  const getFullTopic = () => {
    const parts = [...selectedTopics];
    if (customTopic.trim()) parts.push(customTopic.trim());
    return parts.join(", ");
  };

  const handleSave = () => {
    if (!result) return;
    const newItem = {
      id: Date.now(),
      date: new Date().toLocaleDateString(),
      grade,
      subject,
      topic: getFullTopic(),
      result
    };
    const newDocs = [newItem, ...savedDocs];
    setSavedDocs(newDocs);
    localStorage.setItem("dzEduGen_saved", JSON.stringify(newDocs));
  };

  const loadSaved = (doc: any) => {
    setGrade(doc.grade);
    setSubject(doc.subject);
    setCustomTopic(doc.topic); // Load full topic string into custom input
    setSelectedTopics([]); // Reset selection visuals
    setResult(doc.result);
  };

  const deleteSaved = (id: number) => {
    const newDocs = savedDocs.filter(d => d.id !== id);
    setSavedDocs(newDocs);
    localStorage.setItem("dzEduGen_saved", JSON.stringify(newDocs));
  };

  const generateContent = async () => {
    const fullTopic = getFullTopic();

    if (!fullTopic) {
      setError("Please select or enter a topic.");
      return;
    }
    setLoading(true);
    setError("");
    setResult(null);

    try {
      const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });
      
      // Determine Language
      const subLower = subject.toLowerCase();
      let targetLang = "Arabic";
      let dir = "rtl";
      if (subLower.includes("french")) { targetLang = "French"; dir = "ltr"; }
      else if (subLower.includes("english")) { targetLang = "English"; dir = "ltr"; }
      else if (subLower.includes("tamazight")) { targetLang = "Tamazight (Tifinagh Script)"; dir = "ltr"; }

      const isPrimary = isPrimaryLevel(grade);
      const isFiveAPExam = grade === "5AP" && docType === "assessment";
      
      // 1. Generate Text Structure
      const prompt = `You are a pedagogical expert for the Algerian National Education system (${isPrimary ? 'Primary' : 'Middle'} School). 
      Create a ${docType} for Grade ${grade}, Subject: ${subject}.
      Topic: ${fullTopic}.
      Language: ${targetLang}.
      
      Strict Rules:
      1. Follow the Algerian Second Generation (2G) program strictly.
      2. Competency Based Approach (CBA).
      3. For ${grade} ${subject}: ensure content is level-appropriate.
      4. CRITICAL: All 'content' arrays MUST be populated. Do NOT return empty content.
      5. If 'questions', provide 3-4 specific questions.
      6. If 'handwriting', provide specific models to copy.
      7. If 'matching', provide pairs like "Apple: Fruit".
      8. If 'table', provide headers and rows.
      9. If an image is needed, use type 'image' and provide a descriptive 'content' string for the image prompt.

      ${isFiveAPExam ? `
      IMPORTANT: 5AP (Cinquième) EXAM STRUCTURE REQUIRED:
      For MATHEMATICS:
      - Activity 1: Operations or Numbers (1.5 pts)
      - Activity 2: Conversions or Measurement (1.5 pts)
      - Activity 3: Geometry or Functions (1.5 pts)
      - Activity 4: Proportionality or Logic (1.5 pts)
      - Situation of Integration: Complex problem with 2-3 steps (4 pts)

      For LANGUAGES (Arabic/French/English):
      - Text: A short, grade-level appropriate reading text about the topic.
      - Part 1: Reading Comprehension (Questions on text).
      - Part 2: Mastery of Language (Grammar, Morphology, Orthography).
      - Part 3: Situation of Integration (Written Expression prompt).
      ` : ""}
      `;

      const responseSchema = {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          subtitle: { type: Type.STRING },
          direction: { type: Type.STRING, enum: ["rtl", "ltr"] },
          language: { type: Type.STRING },
          sections: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                type: { type: Type.STRING, enum: ["text", "questions", "handwriting", "image", "matching", "table"] },
                heading: { type: Type.STRING },
                points: { type: Type.NUMBER },
                content: { type: Type.ARRAY, items: { type: Type.STRING }, description: "REQUIRED. Must not be empty." },
                headers: { type: Type.ARRAY, items: { type: Type.STRING } },
                rows: { type: Type.ARRAY, items: { type: Type.ARRAY, items: { type: Type.STRING } } }
              },
              required: ["type", "content"]
            }
          }
        },
        required: ["title", "direction", "sections"]
      };

      const textResponse = await ai.models.generateContent({
        model: "gemini-3-pro-preview",
        contents: prompt,
        config: {
          responseMimeType: "application/json",
          responseSchema: responseSchema,
        }
      });

      if (!textResponse.text) throw new Error("No text response");
      const data = JSON.parse(textResponse.text);

      // 2. Generate Images (if any)
      const sectionsWithImages = await Promise.all(data.sections.map(async (section: any) => {
        if (section.type === 'image' && section.content && section.content.length > 0) {
          try {
            const imgResponse = await ai.models.generateContent({
              model: 'gemini-2.5-flash-image',
              contents: {
                parts: [{ text: "Simple educational illustration, white background: " + section.content[0] }]
              }
            });
            
            // Correctly find the inlineData part
            let base64Data = null;
            if (imgResponse.candidates?.[0]?.content?.parts) {
               for (const part of imgResponse.candidates[0].content.parts) {
                 if (part.inlineData) {
                   base64Data = part.inlineData.data;
                   break;
                 }
               }
            }

            if (base64Data) {
              return { ...section, imageUrl: `data:image/png;base64,${base64Data}` };
            } else {
               return { ...section, error: true };
            }
          } catch (e) {
            console.error("Image gen error", e);
            return { ...section, error: true };
          }
        }
        return section;
      }));

      data.sections = sectionsWithImages;
      setResult(data);

    } catch (err: any) {
      console.error(err);
      setError(err.message || "Failed to generate content.");
    } finally {
      setLoading(false);
    }
  };

  const openPrintWindow = () => {
    if (!result) return;
    
    const printWindow = window.open('', '_blank', 'width=800,height=1000');
    if (!printWindow) {
      alert("Pop-up blocked. Please allow pop-ups for printing.");
      return;
    }

    // Clone styles
    const styles = Array.from(document.querySelectorAll('style, link[rel="stylesheet"]'))
      .map(node => node.outerHTML)
      .join('');

    const content = document.getElementById('printable-area')?.innerHTML || '';
    const dir = result.direction || 'ltr';

    printWindow.document.write(`
      <!DOCTYPE html>
      <html lang="${result.language === 'Arabic' ? 'ar' : 'en'}" dir="${dir}">
      <head>
        <title>${result.title}</title>
        <script src="https://cdn.tailwindcss.com"></script>
        <script>
          tailwind.config = {
            theme: {
              extend: {
                fontFamily: {
                  sans: ['Inter', 'sans-serif'],
                  arabic: ['Cairo', 'sans-serif'],
                  tamazight: ['"Noto Sans Tifinagh"', 'sans-serif'],
                  handwriting: ['Dancing Script', 'cursive'],
                  script: ['Lexend', 'sans-serif'],
                  comic: ['"Comic Sans MS"', '"Chalkboard SE"', 'sans-serif'],
                },
                colors: {
                  dzGreen: '#006233', dzRed: '#D21034', pastelBlue: '#E0F2F1', pastelYellow: '#FFF9C4', pastelPink: '#F8BBD0'
                }
              }
            }
          }
        </script>
        <link href="https://fonts.googleapis.com/css2?family=Cairo:wght@400;700&family=Dancing+Script&family=Lexend&family=Noto+Sans+Tifinagh&display=swap" rel="stylesheet">
        <style>
          @page { size: A4; margin: 10mm; }
          body { -webkit-print-color-adjust: exact; print-color-adjust: exact; background: white; }
          .seyes-lines {
            background-image: linear-gradient(0deg, #b5b5ff 1px, transparent 1px), linear-gradient(0deg, #e8e8ff 1px, transparent 1px), linear-gradient(0deg, #e8e8ff 1px, transparent 1px), linear-gradient(0deg, #e8e8ff 1px, transparent 1px), linear-gradient(90deg, #ffdcd9 1px, transparent 1px);
            background-size: 100% 32px, 100% 8px, 100% 8px, 100% 8px, 32px 100%;
            background-position: 0 0, 0 8px, 0 16px, 0 24px, 40px 0;
            line-height: 32px; padding-left: 50px;
          }
          .standard-lines {
            background-image: linear-gradient(#999 1px, transparent 1px);
            background-size: 100% 2.5rem;
            line-height: 2.5rem;
          }
          /* Force visibility in print window */
          * { visibility: visible !important; }
        </style>
      </head>
      <body>
        <div class="p-8 w-full max-w-[210mm] mx-auto">
          ${content}
        </div>
        <script>
          // Wait for images and fonts
          window.onload = () => {
            setTimeout(() => { window.print(); }, 500);
          };
        </script>
      </body>
      </html>
    `);
    printWindow.document.close();
  };

  const handleWordExport = async () => {
    if (!result) return;

    const isPrimary = isPrimaryLevel(grade);
    const fontName = isPrimary ? "Comic Sans MS" : "Times New Roman";
    const headingColor = isPrimary ? "1E40AF" : "006233"; // Blue vs Green

    const children = [];

    // Header
    children.push(
        new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
                new TextRun({ text: "People's Democratic Republic of Algeria", size: 20, color: "666666" }),
            ],
        }),
        new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
                new TextRun({ text: "Ministry of National Education", bold: true, size: 24, color: "333333" }),
            ],
            spacing: { after: 400 },
        }),
        new Paragraph({
            alignment: AlignmentType.RIGHT,
            children: [
                new TextRun({ text: `${grade} - ${subject}`, bold: true, size: 24, color: headingColor }),
            ],
        }),
        new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
                new TextRun({ text: result.title, bold: true, size: 36, color: headingColor, font: fontName }),
            ],
            spacing: { before: 200, after: 100 },
        }),
        new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
                new TextRun({ text: result.subtitle, size: 24, italics: true }),
            ],
            spacing: { after: 400 },
        })
    );

    // Sections
    for (const section of result.sections) {
        // Heading
        if (section.heading) {
            children.push(
                new Paragraph({
                    children: [new TextRun({ text: section.heading, bold: true, size: 28, color: headingColor, font: fontName })],
                    spacing: { before: 300, after: 100 },
                })
            );
        }

        if (section.type === "text" && section.content) {
            for (const line of section.content) {
                children.push(
                    new Paragraph({
                        children: [new TextRun({ text: line, size: 24, font: fontName })],
                        spacing: { after: 120 },
                    })
                );
            }
        } else if (section.type === "questions" && section.content) {
            for (let i = 0; i < section.content.length; i++) {
                children.push(
                    new Paragraph({
                        children: [
                            new TextRun({ text: `${i + 1}. `, bold: true, color: headingColor }),
                            new TextRun({ text: section.content[i], size: 24, font: fontName }),
                        ],
                        spacing: { after: 120 },
                    })
                );
            }
        } else if (section.type === "table" && section.rows) {
            const tableRows = [];
            if (section.headers) {
                tableRows.push(
                    new TableRow({
                        children: section.headers.map((h: string) => new TableCell({
                            children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, color: "FFFFFF" })] })],
                            shading: { fill: headingColor, type: ShadingType.CLEAR, color: "auto" },
                        })),
                    })
                );
            }
            for (const r of section.rows) {
                tableRows.push(
                    new TableRow({
                        children: r.map((c: string) => new TableCell({
                            children: [new Paragraph({ text: c })],
                        })),
                    })
                );
            }
            children.push(new Table({ rows: tableRows, width: { size: 100, type: WidthType.PERCENTAGE } }));
        } else if (section.type === "matching" && section.content) {
             // Create a visual matching table
             const rows = section.content.map((line: string) => {
                 const parts = line.split(/->|:|--/);
                 return new TableRow({
                     children: [
                         new TableCell({ children: [new Paragraph(parts[0] || "")] }),
                         new TableCell({ children: [new Paragraph("•")] }), // Dot
                         new TableCell({ children: [new Paragraph("•")] }), // Dot
                         new TableCell({ children: [new Paragraph(parts[1] || "")] }),
                     ]
                 });
             });
             children.push(new Table({
                 rows: rows,
                 width: { size: 100, type: WidthType.PERCENTAGE },
                 borders: {
                     top: { style: BorderStyle.NONE, size: 0, color: "auto" },
                     bottom: { style: BorderStyle.NONE, size: 0, color: "auto" },
                     left: { style: BorderStyle.NONE, size: 0, color: "auto" },
                     right: { style: BorderStyle.NONE, size: 0, color: "auto" },
                     insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "auto" },
                     insideVertical: { style: BorderStyle.NONE, size: 0, color: "auto" },
                 }
             }));
        } else if (section.type === "handwriting" && section.content) {
             for(const text of section.content) {
                 children.push(new Paragraph({
                     children: [new TextRun({ text: text, font: "Segoe Script", size: 48 })],
                     spacing: { before: 200 }
                 }));
                 // Add lines
                 children.push(new Paragraph({
                     border: { bottom: { style: BorderStyle.DOTTED, size: 1, space: 1, color: "CCCCCC" } },
                     spacing: { after: 400 }
                 }));
             }
        }
    }

    // Footer
    children.push(
        new Paragraph({
            children: [new TextRun({ text: "DzEduGen • 2025/2026", size: 16, color: "999999" })],
            alignment: AlignmentType.CENTER,
            spacing: { before: 600 },
        })
    );

    const doc = new Document({
        sections: [{
            properties: {},
            children: children,
        }],
    });

    const blob = await Packer.toBlob(doc);
    FileSaver.saveAs(blob, `${result.title}.docx`);
  };

  return (
    <div className="flex h-full flex-col md:flex-row font-sans">
      {/* Sidebar */}
      <div className="w-full md:w-80 bg-dzGreen text-white p-6 flex flex-col gap-6 shadow-xl z-10 overflow-y-auto md:h-screen">
        <div>
          <h1 className="text-2xl font-bold flex items-center gap-2">
            <span>🇩🇿</span> DzEduGen
          </h1>
          <p className="text-green-200 text-sm mt-1">Algerian School AI</p>
        </div>

        <div className="flex flex-col gap-4">
          <div className="flex flex-col gap-1">
            <label className="text-xs font-semibold uppercase tracking-wider text-green-200">Level</label>
            <select value={grade} onChange={(e) => { setGrade(e.target.value); setSubject(SUBJECTS[e.target.value]?.[0] || ""); }} className="bg-white/10 border border-green-600 rounded p-2 text-white focus:outline-none focus:ring-2 focus:ring-yellow-400 text-sm">
              {GRADES.map(g => <option key={g.id} value={g.id} className="text-gray-900">{g.label}</option>)}
            </select>
          </div>

          <div className="flex flex-col gap-1">
            <label className="text-xs font-semibold uppercase tracking-wider text-green-200">Subject</label>
            <select value={subject} onChange={(e) => setSubject(e.target.value)} className="bg-white/10 border border-green-600 rounded p-2 text-white focus:outline-none focus:ring-2 focus:ring-yellow-400 text-sm">
              {subjects.map(s => <option key={s} value={s} className="text-gray-900">{s}</option>)}
            </select>
          </div>

          <div className="flex flex-col gap-1">
            <label className="text-xs font-semibold uppercase tracking-wider text-green-200">Document Type</label>
            <select value={docType} onChange={(e) => setDocType(e.target.value)} className="bg-white/10 border border-green-600 rounded p-2 text-white focus:outline-none focus:ring-2 focus:ring-yellow-400 text-sm">
              {DOC_TYPES.map(t => <option key={t.id} value={t.id} className="text-gray-900">{t.label}</option>)}
            </select>
          </div>

          <div className="flex flex-col gap-1">
            <div className="flex justify-between items-center">
              <label className="text-xs font-semibold uppercase tracking-wider text-green-200">Topic Suggestions</label>
              {selectedTopics.length > 0 && (
                <button onClick={() => setSelectedTopics([])} className="text-[10px] text-red-300 hover:text-red-100 underline">Clear</button>
              )}
            </div>
            <div className="flex flex-wrap gap-2 max-h-32 overflow-y-auto scrollbar-thin scrollbar-thumb-green-700">
              {topics.length > 0 ? topics.map((t: string, i: number) => (
                <button key={i} onClick={() => toggleTopic(t)} className={`text-xs px-2 py-1 rounded text-left truncate max-w-full transition-colors border ${selectedTopics.includes(t) ? 'bg-yellow-400 text-dzGreen font-bold border-yellow-500' : 'bg-white/20 hover:bg-white/30 text-white border-transparent'}`}>
                  {t}
                </button>
              )) : <span className="text-xs text-white/50">Select a grade/subject</span>}
            </div>
          </div>

          <div className="flex flex-col gap-1">
            <label className="text-xs font-semibold uppercase tracking-wider text-green-200">Custom Topic / Details</label>
            <textarea value={customTopic} onChange={(e) => setCustomTopic(e.target.value)} placeholder="e.g., Past Tense, Solar System... (Combined with selections above)" className="bg-white/10 border border-green-600 rounded p-3 text-white placeholder-green-300/50 h-20 focus:outline-none focus:ring-2 focus:ring-yellow-400 resize-none text-sm" />
          </div>

          <div className="flex flex-col gap-1">
             <label className="text-xs font-semibold uppercase tracking-wider text-green-200">Layout</label>
             <select value={layout} onChange={(e) => setLayout(e.target.value)} className="bg-white/10 border border-green-600 rounded p-2 text-white text-sm">
               <option value="single" className="text-gray-900">Single (A4)</option>
               <option value="two-up" className="text-gray-900">Eco Mode (2 per page)</option>
             </select>
          </div>

          <button onClick={generateContent} disabled={loading} className={`mt-2 py-3 px-4 rounded font-bold shadow-lg transition-all flex justify-center items-center gap-2 ${loading ? "bg-gray-500 cursor-not-allowed" : "bg-dzRed hover:bg-red-700 active:scale-95"}`}>
            {loading ? <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></div> : "Generate Document"}
          </button>

          {result && (
            <>
              <div className="grid grid-cols-2 gap-2">
                <button onClick={openPrintWindow} className="py-2 px-3 bg-white text-dzGreen font-bold rounded hover:bg-gray-50 shadow flex items-center justify-center gap-2 text-sm">
                  <span>🖨️</span> Print / PDF
                </button>
                <button onClick={handleWordExport} className="py-2 px-3 bg-blue-600 text-white font-bold rounded hover:bg-blue-700 shadow flex items-center justify-center gap-2 text-sm">
                  <span>📄</span> Word
                </button>
              </div>
              <button onClick={handleSave} className="w-full py-2 px-3 bg-yellow-500 text-white font-bold rounded hover:bg-yellow-600 shadow text-sm">
                 💾 Save for Later
              </button>
            </>
          )}
          
          {savedDocs.length > 0 && (
            <div className="mt-4 border-t border-green-600 pt-4">
              <h3 className="text-xs font-bold uppercase mb-2">Saved Documents</h3>
              <div className="flex flex-col gap-2 max-h-40 overflow-y-auto">
                {savedDocs.map(doc => (
                  <div key={doc.id} className="bg-white/5 p-2 rounded flex justify-between items-center text-xs">
                    <div onClick={() => loadSaved(doc)} className="cursor-pointer hover:text-yellow-300 truncate w-32">
                      <div className="font-bold">{doc.subject}</div>
                      <div className="opacity-70">{doc.date}</div>
                    </div>
                    <button onClick={() => deleteSaved(doc.id)} className="text-red-300 hover:text-red-100">✕</button>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
        
        {error && <div className="bg-red-500/20 border border-red-500 text-red-100 text-xs p-2 rounded mt-auto">{error}</div>}
        <div className="mt-auto text-xs text-green-300 opacity-60">Powered by Google Gemini 3 Preview</div>
      </div>

      {/* Main Content Area */}
      <div className="flex-1 bg-gray-200 overflow-y-auto p-4 md:p-8 flex justify-center items-start">
        {!result && !loading && (
          <div className="flex flex-col items-center justify-center h-full text-gray-400 mt-20">
            <div className="text-6xl mb-4">🇩🇿</div>
            <p className="text-lg font-medium">Select options and generate content</p>
            <p className="text-sm mt-2 opacity-70">Aligned with 2025/2026 Ministry Program</p>
          </div>
        )}

        {loading && (
          <div className="flex flex-col items-center justify-center h-full mt-20 gap-4">
            <div className="w-16 h-16 border-4 border-dzGreen border-t-dzRed rounded-full animate-spin"></div>
            <p className="text-dzGreen font-medium animate-pulse">Consulting the Curriculum...</p>
          </div>
        )}

        {result && (
          <div id="printable-area" dir={result.direction} className={`bg-white shadow-2xl w-full ${layout === 'single' ? 'max-w-[210mm] min-h-[297mm] p-[15mm]' : 'max-w-[210mm] min-h-[148mm] p-[10mm]'}`}>
             {layout === 'single' ? (
               <DocumentView result={result} grade={grade} subject={subject} layout={layout} />
             ) : (
               <div className="flex flex-col h-full">
                 <div className="flex-1 border-b-2 border-dashed border-gray-300 pb-8 mb-8">
                    <DocumentView result={result} grade={grade} subject={subject} layout={layout} isCompact={true} />
                 </div>
                 <div className="flex-1 pt-4">
                    <DocumentView result={result} grade={grade} subject={subject} layout={layout} isCompact={true} />
                 </div>
               </div>
             )}
          </div>
        )}
      </div>
    </div>
  );
}

const root = createRoot(document.getElementById("root")!);
root.render(<App />);