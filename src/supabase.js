// ============================================================
// ITAEB · Reserves — Connexió amb Supabase
// Si no hi ha variables d'entorn configurades, l'aplicació
// funciona en MODE DEMO (dades en memòria, com el prototip).
// ============================================================
import { createClient } from "@supabase/supabase-js";

const URL = import.meta.env.VITE_SUPABASE_URL;
const KEY = import.meta.env.VITE_SUPABASE_ANON_KEY;

export const DEMO = !URL || !KEY;
export const supabase = DEMO ? null : createClient(URL, KEY);

/* ---------- Autenticació ---------- */
export async function entrarAmbGoogle() {
  if (DEMO) return { error: null };
  return supabase.auth.signInWithOAuth({
    provider: "google",
    options: {
      queryParams: { hd: "itaeb.cat", prompt: "select_account" },
      redirectTo: window.location.origin,
    },
  });
}

export async function sortir() {
  if (DEMO) return;
  await supabase.auth.signOut();
}

export function onSessio(callback) {
  if (DEMO) return () => {};
  supabase.auth.getSession().then(({ data }) => callback(data.session));
  const { data: sub } = supabase.auth.onAuthStateChange((_e, s) => callback(s));
  return () => sub.subscription.unsubscribe();
}

/* ---------- Errors en català ----------
   La base de dades respon en anglès i amb codis. Aquí es tradueixen
   els que l'usuari es pot trobar, i es conserven els missatges que ja
   escrivim nosaltres en català (els dels triggers). */
export function tradueixError(e) {
  if (!e) return new Error("Error desconegut.");
  const msg = String(e.message || e || "");
  const codi = e.code || "";
  let txt;
  if (/failed to fetch|networkerror|load failed|network request failed/i.test(msg)) txt = "Sense connexió amb el servidor. Comprova la connexió i torna-ho a provar.";
  else if (codi === "23P01" || /sense_solapament|exclusion constraint/i.test(msg)) txt = "Aquest espai ja està reservat en aquesta franja. Tria'n una altra.";
  else if (/hores_valides/.test(msg)) txt = "En una reserva d'un sol dia, l'hora de fi ha de ser posterior a la d'inici.";
  else if (/data_fi_valida/.test(msg)) txt = "La data de retorn no pot ser anterior a la de recollida.";
  else if (/quantitat_positiva/.test(msg)) txt = "La quantitat ha de ser com a mínim 1.";
  else if (/persones_positives/.test(msg)) txt = "Indica quantes persones hi haurà (com a mínim 1).";
  else if (/reserves_professors_check/.test(msg)) txt = "Com a màxim es poden indicar 3 professors.";
  else if (/usuaris_email_check/.test(msg)) txt = "El correu ha de ser del centre (@itaeb.cat).";
  else if (/row-level security|permission denied/i.test(msg)) txt = "No tens permís per fer aquesta acció.";
  else if (codi === "23505") txt = "Ja existeix un registre amb aquest nom o codi.";
  else if (codi === "23503") txt = "No es pot esborrar: està en ús en un altre lloc.";
  else txt = msg; // missatges propis dels triggers (ja en català) i la resta
  const err = new Error(txt); err.code = codi; err.original = msg;
  return err;
}
const llança = (error) => { if (error) throw tradueixError(error); };

/* Supabase torna com a màxim 1000 files per consulta. Aquesta funció
   les va demanant per pàgines fins que no n'hi ha més (o fins a `max`). */
async function totes(consulta, max = 20000) {
  const PAG = 1000; const out = [];
  for (let des = 0; des < max; des += PAG) {
    const { data, error } = await consulta().range(des, Math.min(des + PAG, max) - 1);
    llança(error);
    out.push(...(data || []));
    if (!data || data.length < PAG) break;
  }
  return out;
}

/* Quan una política de seguretat no deixa modificar una fila, Supabase no
   dona error: simplement no en modifica cap. Sense aquesta comprovació,
   la pantalla diria «desat» i la base de dades no hauria canviat. */
function comprovaFiles(data, esperades) {
  const n = (data || []).length;
  if (n < esperades) {
    const e = new Error(esperades === 1
      ? "No s'ha desat: no tens permís per modificar aquesta reserva, o ja l'ha canviat una altra persona."
      : `Només s'han pogut desar ${n} de ${esperades}: de la resta no tens permís, o ja les ha canviat una altra persona.`);
    e.code = "sense_files"; throw e;
  }
}

const ROL_APP = { alumne: "Alumne", professor: "Professor", consergeria: "Consergeria", administrador: "Administrador" };
const ROL_DB = { Alumne: "alumne", Professor: "professor", Consergeria: "consergeria", Administrador: "administrador" };

/* ---------- Conversions BD <-> aplicació ---------- */
const matDeDB = (m) => ({
  codi: m.codi, nom: m.nom, cat: m.categoria || "Altres", marca: m.marca || "—",
  unitats: m.unitats ?? 1, ubic: m.ubicacio || "Magatzem", estat: m.estat || "Disponible",
  codiBarres: m.codi_barres || "", maleta: !!m.maleta, incidencia: m.incidencia || undefined,
});
const matADB = (m) => ({
  codi: m.codi, nom: m.nom, categoria: m.cat, marca: m.marca, unitats: m.unitats,
  ubicacio: m.ubic, estat: m.estat, codi_barres: m.codiBarres || null, maleta: !!m.maleta,
});
const resDeDB = (r) => ({
  id: r.id, lot: r.lot || undefined, tipus: r.tipus, ref: r.ref, refNom: r.ref_nom,
  quantitat: r.quantitat ?? 1, sol: r.sol_nom || r.sol_email, solEmail: r.sol_email,
  rol: ROL_APP[r.rol_sol] || "Alumne", professors: r.professors || [],
  professor: (r.professors || [])[0] || "", profsRecollida: r.profs_recollida || [],
  responsable: r.responsable_email ? { nom: r.responsable_nom || r.responsable_email, email: r.responsable_email } : undefined,
  assignatura: r.assignatura || "", data: r.data, dataFi: r.data_fi || r.data, ini: (r.hora_ini || "").slice(0, 5), fi: (r.hora_fi || "").slice(0, 5),
  persones: r.persones || undefined, motiu: r.motiu || "", foraHorari: !!r.fora_horari,
  estat: r.estat, motiuIncidencia: r.motiu_incidencia || "", retornat: r.retornat || undefined,
  origen: r.origen || undefined,
});
const resADB = (r) => ({
  lot: r.lot || null, tipus: r.tipus, ref: r.ref, ref_nom: r.refNom, quantitat: r.quantitat ?? 1,
  sol_email: r.solEmail, sol_nom: r.sol, rol_sol: ROL_DB[r.rol] || "alumne",
  professors: r.professors || [], profs_recollida: r.profsRecollida || [],
  responsable_email: r.responsable ? r.responsable.email : null,
  responsable_nom: r.responsable ? r.responsable.nom : null,
  assignatura: r.assignatura || null, data: r.data, data_fi: r.dataFi || r.data, hora_ini: r.ini, hora_fi: r.fi,
  persones: r.persones || null, motiu: r.motiu || null, fora_horari: !!r.foraHorari,
  estat: r.estat, origen: r.origen || null,
});

/* ---------- Lectures ---------- */
export const db = {
  async perfil(email, nomGoogle) {
    const { data, error } = await supabase.from("usuaris").select("nom, rol, veu_tot, actiu").eq("email", email).maybeSingle();
    llança(error);
    const actiu = data ? data.actiu !== false : true;
    // Si encara no consta a la taula usuaris, es mostra el nom del compte de Google
    return { nom: data?.nom || nomGoogle || email.split("@")[0], rol: (actiu && ROL_APP[data?.rol]) || "Alumne", veuTot: actiu && !!data?.veu_tot };
  },

  async carregaTot() {
    // Si alguna lectura falla, es diu: abans es mostrava l'inventari o les
    // reserves buits sense cap avís.
    const [mat, esp, pro, ass, usu, res, hor] = await Promise.all([
      totes(() => supabase.from("material").select("*").order("categoria").order("nom").order("codi")),
      totes(() => supabase.from("espais").select("*").order("nom")),
      totes(() => supabase.from("protocols").select("*").order("espai").order("dia").order("hora_ini")),
      totes(() => supabase.from("assignatures").select("nom, professors").order("nom")),
      totes(() => supabase.from("usuaris").select("email, nom, rol, grup, actiu").order("nom").order("email")),
      // les més recents primer; n'hi ha prou amb les 3000 últimes per al calendari i l'historial
      totes(() => supabase.from("reserves").select("*").order("data", { ascending: false }).order("id", { ascending: false }), 3000),
      totes(() => supabase.from("horari_lectiu").select("*").order("espai").order("dia").order("hora_ini")),
    ]);
    const usuaris = usu.filter((u) => u.actiu !== false);
    const protocols = {};
    pro.forEach((p) => {
      if (!protocols[p.espai]) protocols[p.espai] = { max: p.max_persones, nota: "", slots: [] };
      protocols[p.espai].slots.push({ dia: p.dia, ini: (p.hora_ini || "").slice(0, 5), fi: (p.hora_fi || "").slice(0, 5) });
      protocols[p.espai].max = p.max_persones;
    });
    return {
      material: mat.map(matDeDB),
      espais: esp.map((e) => ({ nom: e.nom, equipament: e.equipament || "", foraHorari: !!e.fora_horari, reservable: e.reservable !== false, responsable: e.responsable_email || "" })),
      protocols,
      assignatures: ass.map((a) => a.nom),
      assigProfs: Object.fromEntries(ass.map((a) => [a.nom, a.professors || []])),
      profes: usuaris.filter((u) => u.rol === "professor").map((u) => ({ nom: u.nom, email: u.email })),
      alumnes: usuaris.filter((u) => u.rol === "alumne").map((u) => ({ nom: u.nom, email: u.email, grup: u.grup || "" })),
      staff: usu.filter((u) => u.rol !== "alumne").map((u) => u.email),
      reserves: res.map(resDeDB),
      horari: hor.map((h) => ({
        espai: h.espai, dia: h.dia,
        ini: (h.hora_ini || "").slice(0, 5), fi: (h.hora_fi || "").slice(0, 5),
        label: h.assignatura || h.grup || "Ocupat",
      })),
    };
  },

  /* ---------- Reserves ---------- */
  async creaReserves(llista) {
    const { data, error } = await supabase.from("reserves").insert(llista.map(resADB)).select();
    llança(error);
    return (data || []).map(resDeDB);
  },
  async canviaEstat(ids, estat, extra = {}) {
    const { data, error } = await supabase.from("reserves").update({ estat, ...extra }).in("id", ids).select("id");
    llança(error); comprovaFiles(data, ids.length);
  },
  async actualitzaReserva(id, patch) {
    const p = {};
    if (patch.data) p.data = patch.data;
    if (patch.dataFi) p.data_fi = patch.dataFi;
    if (patch.ini) p.hora_ini = patch.ini;
    if (patch.fi) p.hora_fi = patch.fi;
    if (patch.motiu !== undefined) p.motiu = patch.motiu;
    if (patch.ref !== undefined) { p.ref = patch.ref; p.ref_nom = patch.refNom || patch.ref; }
    if (patch.quantitat !== undefined) p.quantitat = patch.quantitat;
    const { data, error } = await supabase.from("reserves").update(p).eq("id", id).select("id");
    llança(error); comprovaFiles(data, 1);
  },

  /* ---------- Material ---------- */
  async actualitzaMaterial(codi, patch) {
    const p = {};
    if (patch.nom !== undefined) p.nom = patch.nom;
    if (patch.cat !== undefined) p.categoria = patch.cat;
    if (patch.marca !== undefined) p.marca = patch.marca;
    if (patch.unitats !== undefined) p.unitats = patch.unitats;
    if (patch.ubic !== undefined) p.ubicacio = patch.ubic;
    if (patch.estat !== undefined) p.estat = patch.estat;
    if (patch.codiBarres !== undefined) p.codi_barres = patch.codiBarres || null;
    if (patch.incidencia !== undefined) p.incidencia = patch.incidencia || null;
    const { data, error } = await supabase.from("material").update(p).eq("codi", codi).select("codi");
    llança(error); comprovaFiles(data, 1);
  },
  async afegeixMaterial(m) {
    const { error } = await supabase.from("material").insert(matADB(m));
    llança(error);
  },
  async esborraMaterial(codi) {
    const { data, error } = await supabase.from("material").delete().eq("codi", codi).select("codi");
    llança(error); comprovaFiles(data, 1);
  },
  async importaMaterial(llista) {
    // Rep els registres JA COMBINATS amb el que hi havia (nom, codi de barres,
    // estat…): abans s'enviava el fitxer tal qual i una columna buida o absent
    // esborrava el valor que hi havia a la base de dades.
    for (let i = 0; i < llista.length; i += 500) {
      const { error } = await supabase.from("material").upsert(llista.slice(i, i + 500).map(matADB), { onConflict: "codi" });
      llança(error);
    }
  },

  /* ---------- Espais i catàlegs ---------- */
  async desaEspais(espais) {
    const { error } = await supabase.from("espais").upsert(
      espais.map((e) => ({ nom: e.nom, equipament: e.equipament, fora_horari: !!e.foraHorari, reservable: e.reservable !== false, responsable_email: e.responsable || null })),
      { onConflict: "nom" }
    );
    llança(error);
  },
  async esborraEspai(nom) {
    const { data, error } = await supabase.from("espais").delete().eq("nom", nom).select("nom");
    llança(error); comprovaFiles(data, 1);
  },
  async afegeixAssignatura(nom) {
    const { error } = await supabase.from("assignatures").insert({ nom });
    llança(error);
  },
  async esborraAssignatura(nom) {
    const { data, error } = await supabase.from("assignatures").delete().eq("nom", nom).select("nom");
    llança(error); comprovaFiles(data, 1);
  },
  async afegeixProfessor(p) {
    // Si ja havia entrat com a alumne (alta automàtica), passa a professor
    const { error } = await supabase.from("usuaris").upsert({ email: p.email, nom: p.nom, rol: "professor", actiu: true }, { onConflict: "email" });
    llança(error);
  },
  async treuProfessor(email) {
    // No s'esborra la fitxa (té reserves, tutories, aules…): es desactiva
    const { data, error } = await supabase.from("usuaris").update({ actiu: false }).eq("email", email).select("email");
    llança(error); comprovaFiles(data, 1);
  },
  async desaUsuaris(llista, rol) {
    for (let i = 0; i < llista.length; i += 500) {
      const { error } = await supabase.from("usuaris").upsert(
        llista.slice(i, i + 500).map((u) => ({ email: u.email, nom: u.nom, rol, grup: u.grup || null })),
        { onConflict: "email" }
      );
      llança(error);
    }
  },
};
