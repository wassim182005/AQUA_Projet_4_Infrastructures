# -*- coding: utf-8 -*-
"""Modèle de données unique : charge les fichiers de donnees/, calcule les scores et vérifie les liens
preuve -> critère -> écart -> risque -> recommandation -> action -> KPI -> preuve de clôture."""
from __future__ import annotations

import copy
from functools import lru_cache

import calcul
import mesures
import partenaire
import pieces as pc
import textes
from commun import lire_csv, lire_yaml, nb, parametres, pct

CHAMPS = ["I1", "I2", "I3", "I4", "I5"]
EXISTENCE = {
    "S": "Existence signalée",
    "A": "Absence signalée, à confirmer",
    "N": "Non transmis",
    "I": "Information indirecte",
}
MATRICE = {"conforme": "Conforme", "partiel": "Partiel", "manquant": "Manquant", "non vérifiable": "Non vérifiable"}


class Modele:
    def __init__(self, saisies=None) -> None:
        self.par = parametres()
        self.ref = lire_csv("referentiel_73_preuves.csv")
        self.codes = [r["code_preuve"] for r in self.ref]
        self.refx = {r["code_preuve"]: r for r in self.ref}
        self.fiches = {p["code"]: p for p in lire_yaml("preuves.yaml")}
        self.brut = {k: lire_yaml(k + ".yaml") for k in ("structure", "ecarts", "risques", "actions")}
        self.kpi = lire_yaml("kpi.yaml")
        self.proc = lire_yaml("processus.yaml")
        self.arbitrages = lire_yaml("arbitrages.yaml")
        self.exigences = lire_yaml("exigences.yaml")
        self.sources = lire_yaml("sources.yaml")
        self.guide = lire_yaml("guide.yaml")
        self.questionnaire = lire_yaml("questionnaire_historique.yaml")
        self.cours = lire_yaml("cours.yaml")
        self.categories = lire_yaml("categories.yaml")
        self.poids = calcul.poids_categories()
        self.base = {p["code_preuve"]: p for p in calcul.preuves_initiales()}
        self.retenues = {p["code_preuve"]: p for p in calcul.preuves_retenues()}
        self.notre = {}  # note et catégorie retenues par notre équipe, corrections acceptées comprises
        for c, p in self.retenues.items():
            n = calcul.note_valide(p["note"])
            self.notre[c] = {"note": None if n is None else int(n) if n == int(n) else float(n), "categorie": p["categorie"]}
        self.initial = calcul.resultats(initial=True)
        self.res = calcul.resultats(initial=False)
        # ordre et parents
        self.criteres = list(dict.fromkeys(r["code_critere"] for r in self.ref))
        self.references = list(dict.fromkeys(r["code_reference"] for r in self.ref))
        self.parents = self.res["parents"]
        self.lib = {}
        for x in self.ref:
            for n in ("preuve", "critere", "reference", "champ", "domaine"):
                self.lib[x[f"code_{n}"]] = x[f"libelle_{n}"].strip()
        self.kx = {x["id"]: x for x in self.kpi}
        self.valide, self.motif_validation = partenaire.validation(self.par)
        from saisies import Saisies
        self.lier(saisies or Saisies())

    def lier(self, saisies) -> None:
        """Relit dans les saisies les preuves, les cotations, les mesures et la mise en commun, puis met les textes à jour."""
        self.pieces = pc.evaluer(pc.controler_fichiers(saisies.lignes("registre", "Pièces"), self), self)
        self.cpt = self.compteurs(self.pieces)
        b = self.brut
        self.risques = copy.deepcopy(b["risques"]["risques"])
        self.ech = {k: v for k, v in b["risques"].items() if k != "risques"}
        self._cotations_saisies(saisies)
        self.risques = textes.rendre(self, self.risques)
        self.struct, self.actions, e = (textes.rendre(self, b[k]) for k in ("structure", "actions", "ecarts"))
        self.a_instruire = b["risques"]["a_instruire"]
        self.regle_priorite, self.ecarts, self.decisions = e["regle_priorite"], e["ecarts"], e["decisions"]
        self.recos, self.ishikawa = e["recommandations"], e["ishikawa"]
        self.ecx, self.rx, self.ax, self.recx = ({x["id"]: x for x in l} for l in (self.ecarts, self.risques, self.actions, self.recos))
        self.kval = mesures.indicateurs(self, saisies)
        self.real = mesures.realisations(self, saisies)
        self.part = partenaire.evaluer(self, saisies)

    @property
    def mesures_connues(self) -> int:
        """Nombre d'indicateurs qui ont une valeur."""
        return sum(1 for x in self.kval.values() if x["valeur"] is not None)

    @property
    def recu(self) -> bool:
        """Contribution partenaire identifiée, relue et complète sur les 73 codes."""
        return self.part["complete"]

    def statuts_communs(self) -> list[str]:
        s = [] if self.part["consolidee"] else [self.part["libelle"]]
        if not self.valide:
            s.append("Processus proposé — validation des acteurs en attente")
        return s or ["Consolidé et validé"]

    def _cotations_saisies(self, saisies) -> None:
        """Reprend les cotations modifiées dans Risques_et_indicateurs.xlsx ; p0, g0… gardent la proposition d'origine."""
        lus = saisies.valeurs.get("risques", {}).get("Registre_risques", {})
        for x in self.risques:
            for k, nom in (("p", "Probabilité"), ("g", "Gravité"), ("p_res", "Probabilité résiduelle"), ("g_res", "Gravité résiduelle")):
                x[k + "0"] = x[k]
                v = lus.get(x["id"], {}).get(nom) if isinstance(lus, dict) else None
                if isinstance(v, (int, float)) and v in (1, 2, 3, 4, 5):  # degré entier de 1 à 5, sinon la proposition est gardée
                    x[k] = int(v)

    def etat_etape(self, e: dict) -> str:
        """État affiché : une étape peut mêler une pratique rapportée et une forme proposée."""
        return e.get("etat_detail") or self.proc["etats"][e["etat"]]["nom"]

    # ---------------------------------------------------------------- accès
    def titre(self, code: str) -> str:
        if code in self.fiches:
            return self.fiches[code]["titre"]
        for g in ("criteres", "references", "champs"):
            if code in self.struct[g]:
                return self.struct[g][code]["titre"]
        return self.lib.get(code, code)

    def score(self, code: str, initial: bool = False):
        r = self.initial if initial else self.res
        if code == "I":
            return r["domaine"]["score"]
        for g in ("criteres", "references", "champs"):
            if code in r[g]:
                return r[g][code]["score"]
        raise KeyError(code)

    def preuves_de(self, code: str) -> list[str]:
        if code == "I":
            return list(self.codes)
        return [r["code_preuve"] for r in self.ref if code in (r["code_critere"], r["code_reference"], r["code_champ"])]

    def criteres_de(self, code: str) -> list[str]:
        return [c for c in self.criteres if code in (c, self.parents[c], self.parents[self.parents[c]])]

    def references_de(self, champ: str) -> list[str]:
        return [r for r in self.references if self.parents[r] == champ]

    def champ_de(self, code: str) -> str:
        return self.refx[code]["code_champ"]

    def membre(self, champ: str) -> dict:
        return next(m for m in self.par["equipe"] if m["champ"] == champ)

    def nom_membre(self, champ: str) -> str:
        m = self.membre(champ)
        return f"{m['nom']} {m['prenom']}"

    def ecarts_du_code(self, code: str) -> list[dict]:
        crit = self.refx[code]["code_critere"]
        return [e for e in self.ecarts if code in e["codes"] or (not e["codes"] and crit in e["criteres"])]

    def criticite(self, r: dict, residuel: bool = False) -> tuple[int, str]:
        s = (r["p_res"] * r["g_res"]) if residuel else (r["p"] * r["g"])
        return s, self.niveau_risque(s)

    def niveau_risque(self, s: int) -> str:
        return next(x["nom"] for x in self.ech["seuils"] if x["min"] <= s <= x["max"])

    def arbitrage_simule(self, a: dict) -> dict | None:
        """Effet d'une note ramenée à 0 sur les codes cités (calcul exact)."""
        if not a.get("simulation"):
            return None
        q = [{**p, "note": 0 if p["code_preuve"] in a["simulation"] else p["note"]} for p in self.retenues.values()]
        r = calcul.calculer(q, self.poids)
        crits = list(dict.fromkeys(self.refx[c]["code_critere"] for c in a["simulation"]))
        champ = self.champ_de(a["simulation"][0])
        return {"criteres": {c: r["criteres"][c]["score"] for c in crits}, "champ": champ,
                "score_champ": r["champs"][champ]["score"], "domaine": r["domaine"]["score"]}

    def incidence(self, a: dict) -> str:
        s = self.arbitrage_simule(a)
        if not s:
            return a["incidence_score"]
        c = " ; ".join(f"{k} : {pct(v)}" for k, v in s["criteres"].items())
        return f"Simulation avec une note de 0 : {c} ; {s['champ']} : {pct(s['score_champ'])} ; domaine : {pct(s['domaine'])}. Calcul indicatif, sans valeur de décision."

    # ---------------------------------------------------------------- compteurs
    def compteurs(self, pieces: list[dict] | None = None) -> dict:
        ex = [self.fiches[c]["existence"] for c in self.codes]
        par, ev = pc.par_code(pieces or [], self), pieces or []
        nb_ = lambda k: sum(1 for x in par.values() if x[k])
        return {"attendus": len(self.codes),
                "notes": sum(1 for p in self.retenues.values() if calcul.note_valide(p["note"]) is not None),
                "signales": ex.count("S"), "absents": ex.count("A"), "non_transmis": ex.count("N"), "indirects": ex.count("I"),
                "attestes": nb_("atteste"), "consultes": nb_("consulte"), "pieces": sum(1 for x in ev if x["rang"] >= 3), "absences": nb_("absent"),
                "justifies": nb_("justifie"), "conflits": nb_("conflit"), "entrees": len(ev), "a_completer": sum(1 for x in ev if x["rang"] < 0 and x["etat"] not in (pc.RETIREE, pc.DOUBLON)),
                "jointes": len({pc.g.norme(x.get("Fichier déposé (chemin relatif)")) for x in ev if x["rang"] >= 1 and pc.g.norme(x.get("Fichier déposé (chemin relatif)"))})}

    # ---------------------------------------------------------------- intégrité
    def verifier(self) -> list[str]:
        """Renvoie la liste des incohérences (vide si tout est lié correctement)."""
        err: list[str] = []
        C = set(self.codes)

        def ok(cond, msg):
            if not cond:
                err.append(msg)

        ok(set(self.fiches) == C and len(self.fiches) == 73, "Fiches de preuve : codes non appariés")
        ok(set(self.struct["criteres"]) == set(self.criteres), "structure.yaml : critères non appariés")
        ok(set(self.struct["references"]) == set(self.references), "structure.yaml : références non appariées")
        for nom, liste in (("EC", self.ecarts), ("R", self.risques), ("K", self.kpi), ("PAC", self.actions), ("REC", self.recos)):
            ids = [x["id"] for x in liste]
            ok(len(ids) == len(set(ids)), f"{nom} : identifiants en double")
        for e in self.ecarts:
            for c in e["codes"]:
                ok(c in C, f"{e['id']} : code inconnu {c}")
                ok(self.refx.get(c, {}).get("code_critere") in e["criteres"], f"{e['id']} : {c} hors de ses critères")
            for r in e["risques"]:
                ok(r in self.rx and e["id"] in self.rx[r]["ecarts"], f"{e['id']} -> {r} : lien non réciproque")
            ok(e["recommandation"] in self.recx and e["id"] in self.recx[e["recommandation"]]["ecarts"], f"{e['id']} -> {e['recommandation']}")
            for a in e["actions"]:
                ok(a in self.ax and e["id"] in self.ax[a]["ecarts"], f"{e['id']} -> {a} : lien non réciproque")
            for k in e["kpi"]:
                ok(k in self.kx, f"{e['id']} : KPI inconnu {k}")
            ok(e["priorite"] in self.regle_priorite, f"{e['id']} : priorité inconnue")
        for r in self.risques:
            for c in r["codes"]:
                ok(c in C, f"{r['id']} : code inconnu {c}")
            for e in r["ecarts"]:
                ok(e in self.ecx and r["id"] in self.ecx[e]["risques"], f"{r['id']} -> {e} : lien non réciproque")
            for a in r["actions"]:
                ok(a in self.ax and r["id"] in self.ax[a]["risques"], f"{r['id']} -> {a} : lien non réciproque")
            for k in r["kpi"]:
                ok(k in self.kx and r["id"] in self.kx[k]["risques"], f"{r['id']} -> {k} : lien non réciproque")
            ok(all(1 <= r[x] <= 5 for x in ("p", "g", "p_res", "g_res")), f"{r['id']} : cotation hors échelle")
            ok(r["solidite"] in self.ech["echelle_solidite"], f"{r['id']} : solidité inconnue")
        for a in self.actions:
            for e in a["ecarts"]:
                ok(e in self.ecx and a["id"] in self.ecx[e]["actions"], f"{a['id']} -> {e} : lien non réciproque")
            for r in a["risques"]:
                ok(r in self.rx, f"{a['id']} : risque inconnu {r}")
            for k in a["kpi"]:
                ok(k in self.kx and a["id"] in self.kx[k]["actions"], f"{a['id']} -> {k} : lien non réciproque")
            ok(a["recommandation"] in self.recx and a["id"] in self.recx[a["recommandation"]]["actions"], f"{a['id']} -> {a['recommandation']}")
            for d in a["dependances"]:
                ok(d in self.ax, f"{a['id']} : dépendance inconnue {d}")
            x = a.get("mesure") or {}
            ok(x.get("kpi") in a["kpi"] if x.get("kpi") else all(x.get(k) for k in ("numerateur", "denominateur", "cible", "source")), f"{a['id']} : mesure de réalisation absente ou incomplète")
        err += mesures.boucles(self.actions)
        for k in self.kpi:
            ok(all(k["id"] in self.ax[a]["kpi"] for a in k["actions"] if a in self.ax), f"{k['id']} : action qui ne cite pas l’indicateur")
            ok(all(k["id"] in self.rx[r]["kpi"] for r in k["risques"] if r in self.rx) or k["type"] == "calcul", f"{k['id']} : risque qui ne cite pas l’indicateur")
            for c in k["codes"]:
                ok(c in C, f"{k['id']} : code inconnu {c}")
                # K16 porte la fiche I5114 ; K15 partage le même code
                ok(self.fiches[c]["kpi"] == k["id"] or k["id"] == "K15", f"{k['id']} : {c} pointe vers {self.fiches[c]['kpi']}")
            for a in k["actions"]:
                ok(a in self.ax, f"{k['id']} : action inconnue {a}")
        couverts = {c for k in self.kpi for c in str(k["champ"]).split(", ")}
        ok(set(CHAMPS) <= couverts, "KPI : un champ n’est pas couvert")
        etapes = {e["id"] for e in self.proc["etapes"]}
        for c in self.codes:
            ok(self.fiches[c]["etape"] in etapes, f"{c} : étape inconnue")
        for e in self.proc["etapes"]:
            for c in e["traces"]:
                ok(c in C, f"{e['id']} : code inconnu {c}")
            for x, d in (("kpi", self.kx), ("risques", self.rx), ("actions", self.ax)):
                for i in e[x]:
                    ok(i in d, f"{e['id']} : {i} inconnu")
        for d in self.decisions:
            for a in d["actions"]:
                ok(a in self.ax, f"{d['id']} : action inconnue {a}")
        prio = [e for e in self.ecarts if e["priorite"] == "P1"]
        ok(all(e["actions"] and e["risques"] for e in prio), "Un écart P1 n’a ni risque ni action")
        for a in self.guide["acteurs_declares"]:
            ok(self.refx[a["preuve"]]["code_critere"] == a["critere"], f"Acteur : {a['preuve']} / {a['critere']}")
            ok(self.base[a["preuve"]]["note"] == a["note"], f"Acteur : note de {a['preuve']}")
            ok(nb(float(100 * self.score(a["critere"], True))) == a["score"], f"Acteur : score de {a['critere']}")
        ok(set(self.guide["ouvertures"]) == set(self.criteres), "Guide : critères non couverts")
        ok(len(self.questionnaire) == 37, "Questionnaire historique : 37 questions attendues")
        ok(len(self.sources) == 30, "Sources : 30 fichiers attendus")
        return err


@lru_cache(maxsize=1)
def modele() -> Modele:
    return Modele()


if __name__ == "__main__":
    m = modele()
    e = m.verifier()
    print("Intégrité des données :", "conforme" if not e else "\n - " + "\n - ".join(e))
    print(m.compteurs())
    for r in m.risques:
        print(r["id"], m.criticite(r), "->", m.criticite(r, True), r["court"])
