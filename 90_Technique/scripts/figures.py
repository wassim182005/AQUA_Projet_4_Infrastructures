# -*- coding: utf-8 -*-
"""Figures des documents Word et PDF (matplotlib). Une teinte pour les données, un accent pour la cible ou le point à retenir."""
from __future__ import annotations

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Rectangle

from commun import COUL, STATUT_COUL, TRAVAIL, nb, pts
from modele import CHAMPS, Modele

DOSSIER = TRAVAIL / "figures"
C = {k: "#" + v for k, v in COUL.items()}
CM = 1 / 2.54
plt.rcParams.update({"font.family": "Calibri", "font.size": 10, "text.color": C["texte"], "axes.labelcolor": C["texte"], "axes.edgecolor": C["gris_clair"],
                     "xtick.color": C["gris"], "ytick.color": C["texte"], "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
                     "svg.fonttype": "none", "figure.dpi": 100, "savefig.dpi": 260, "axes.unicode_minus": True})


def _sauver(fig, nom: str):
    DOSSIER.mkdir(parents=True, exist_ok=True)
    p = DOSSIER / f"{nom}.png"
    fig.savefig(p, facecolor="white", bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)
    return p


def champs(m: Modele, nom="champs", hauteur=7.6):
    """Scores des cinq champs et du domaine face à la cible."""
    lignes = [*CHAMPS, "I"]
    v = [0 if m.score(c) is None else 100 * float(m.score(c)) for c in lignes]
    y = [5.6, 4.6, 3.6, 2.6, 1.6, 0.2]
    fig, ax = plt.subplots(figsize=(16.6 * CM, hauteur * CM))
    bornes = [0, 20, 45, 70, 88, 100]
    for i, (a, b) in enumerate(zip(bornes, bornes[1:])):
        ax.add_patch(Rectangle((a, -0.35), b - a, 6.6, facecolor=C["tres_clair"] if i % 2 else "white", edgecolor="none", zorder=0))
        ax.text((a + b) / 2, -0.62, f"Niveau {i + 1}", ha="center", va="top", fontsize=9, color=C["gris"])
    ax.barh(y, v, height=0.62, color=[C["petrole"]] * 5 + [C["encre"]], zorder=3)
    for yi, vi, c in zip(y, v, lignes):
        if m.score(c) is None:  # une note manque : aucun score, donc aucune barre
            ax.text(1.5, yi, "Incomplet : une note manque", ha="left", va="center", color=C["accent"], fontsize=10, fontweight="bold", zorder=4)
            ax.text(101.5, yi, "ND", ha="left", va="center", fontsize=10, color=C["texte"])
            continue
        e = float(m.score(c)) - float(m.par["cible"])
        if vi < 12:  # barre trop courte pour porter sa valeur
            ax.text(vi + 1, yi, nb(vi) + " %", ha="left", va="center", color=C["texte"], fontsize=10, fontweight="bold", zorder=4)
            ax.text(101.5, yi, f"{pts(e)} pts", ha="left", va="center", fontsize=10, color=C["texte"])
            continue
        ax.text(vi - 1.2, yi, nb(vi) + " %", ha="right", va="center", color="white", fontsize=10, fontweight="bold", zorder=4)
        ax.text(101.5, yi, f"{pts(e)} pts", ha="left", va="center", fontsize=10, color=C["texte"])
    ax.plot([70, 70], [-0.35, 6.25], color=C["accent"], lw=1.6, ls=(0, (5, 3)), zorder=5)
    ax.text(70, 6.35, "Cible de l’équipe : 70 %", ha="center", va="bottom", color=C["accent"], fontsize=10, fontweight="bold")
    ax.text(101.5, 6.35, "Écart", ha="left", va="bottom", fontsize=10, color=C["gris"])
    ax.set_yticks(y, [f"{c} · {t}" for c, t in zip(lignes, [_court(m, c) for c in CHAMPS] + ["Domaine : Infrastructures"])])
    ax.get_yticklabels()[-1].set_fontweight("bold")
    ax.set_xlim(0, 100)
    ax.set_ylim(-0.36, 6.9)
    ax.set_xticks([])
    ax.tick_params(length=0)
    ax.spines["bottom"].set_visible(False)
    return _sauver(fig, nom)


def _court(m: Modele, c: str) -> str:
    return {"I1": "Administration", "I2": "Pédagogie", "I3": "Science et recherche", "I4": "Santé, sport, socioculturel", "I5": "Entretien et HSE"}.get(c) or m.titre(c)


def deficit(m: Modele, nom="deficit"):
    """Part signée de chaque champ dans l'écart du domaine à sa cible. None si une note manque."""
    if m.score("I") is None:
        return None
    d = [(c, 100 * (float(m.score(c)) - float(m.par["cible"])) / 5) for c in CHAMPS]
    fig, ax = plt.subplots(figsize=(16.6 * CM, 5.4 * CM))
    y = list(range(5, 0, -1))
    pire = min(d, key=lambda x: x[1])[0]
    ax.barh(y, [v for _, v in d], height=0.6, color=[C["accent"] if c == pire and v < 0 else C["petrole"] for c, v in d], zorder=3)
    for yi, (c, v) in zip(y, d):  # négatif : points perdus, à gauche du zéro ; positif : points gagnés, à droite
        ax.text(v + (0.08 if v > 0 else -0.08), yi, pts(v / 100), va="center", ha="left" if v > 0 else "right", fontsize=10, fontweight="bold")
    ax.set_yticks(y, [f"{c} · {_court(m, c)}" for c in CHAMPS])
    bas, haut = min(0, *(v for _, v in d)), max(0, *(v for _, v in d))
    ax.set_xlim(bas - 1, haut + 1 if haut else 0.05)
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
    ax.tick_params(length=0)
    ax.plot([0, 0], [0.5, 5.5], color=C["gris_clair"], lw=1)
    ax.text(0 if haut == 0 else bas - 1, 0.05, f"Total : {pts(sum(v for _, v in d) / 100)} points entre le score du domaine et la cible", fontsize=10, color=C["gris"], va="top", ha="right" if haut == 0 else "left")
    ax.set_ylim(-0.1, 5.5)
    return _sauver(fig, nom)


def criteres(m: Modele, nom="criteres"):
    """Scores des 22 critères, groupés par champ."""
    fig, ax = plt.subplots(figsize=(16.6 * CM, 13.2 * CM))
    y, ys, labs, vals, haut = 0, [], [], [], []
    for ch in CHAMPS:
        for c in m.criteres_de(ch):
            ys.append(-y)
            labs.append(f"{c} · {m.titre(c)}")
            v = None if m.score(c) is None else 100 * float(m.score(c))
            vals.append(v)
            haut.append(v is not None and v >= 70)
            y += 1
        y += 0.45
    ax.barh(ys, [v or 0 for v in vals], height=0.66, color=[C["encre"] if h else C["petrole"] for h in haut], zorder=3)
    for a, v, h in zip(ys, vals, haut):  # au-delà de la cible, la valeur sort de la barre pour ne pas croiser la ligne
        dehors = h or v is None or v < 12
        ax.text(1 if v is None else v + 1 if dehors else v - 1, a, "Incomplet" if v is None else nb(v), va="center", ha="left" if dehors else "right", fontsize=9, fontweight="bold", color=C["accent"] if v is None else C["encre"] if dehors else "white", zorder=5)
    ax.plot([70, 70], [0.6, ys[-1] - 0.6], color=C["accent"], lw=1.5, ls=(0, (5, 3)), zorder=4)
    ax.text(70, 0.75, "Cible : 70 %", ha="center", va="bottom", color=C["accent"], fontsize=10, fontweight="bold")
    ax.set_yticks(ys, labs, fontsize=9)
    ax.set_xlim(0, 100)
    ax.set_ylim(ys[-1] - 0.6, 1.8)
    ax.set_xticks([])
    ax.tick_params(length=0)
    ax.spines["bottom"].set_visible(False)
    return _sauver(fig, nom)


def _grille(ax, m: Modele, residuel: bool, titre: str, taille=9.5, plat=False):
    for p in range(1, 6):
        for g in range(1, 6):
            ax.add_patch(Rectangle((g - 0.5, p - 0.5), 1, 1, facecolor="#" + STATUT_COUL[m.niveau_risque(p * g)], edgecolor="white", lw=2))
    cases: dict[tuple[int, int], list[str]] = {}
    for r in m.risques:
        cases.setdefault((r["p_res"], r["g_res"]) if residuel else (r["p"], r["g"]), []).append(r["id"])
    for (p, g), ids in cases.items():
        ids.sort()
        pas = 3 if plat and len(ids) > 4 else 2
        lignes = [ids[i:i + pas] for i in range(0, len(ids), pas)]
        for i, l in enumerate(lignes):
            ax.text(g, p + ((len(lignes) - 1) * 0.15 - i * 0.30) * (1.35 if plat else 1), "  ".join(l), ha="center", va="center", fontsize=taille, fontweight="bold", color=C["encre"])
    ax.set_xlim(0.5, 5.5)
    ax.set_ylim(0.5, 5.5)
    ax.set_aspect("auto" if plat else "equal")
    ax.set_xticks(range(1, 6), [f"{x['n']}\n{x['nom']}" for x in m.ech["echelle_gravite"]], fontsize=8.5)
    ax.set_yticks(range(1, 6), [f"{x['nom']}  {x['n']}" for x in m.ech["echelle_probabilite"]], fontsize=8.5)
    ax.tick_params(length=0)
    for s in ax.spines.values():
        s.set_visible(False)
    ax.set_xlabel("Gravité", fontsize=10, fontweight="bold")
    ax.set_title(titre, fontsize=11.5, fontweight="bold", color=C["encre"], loc="left", pad=8)


def risques(m: Modele, nom="risques", deux=True, largeur=24.5, hauteur=None):
    """Carte 5 x 5 : exposition actuelle et, si demandé, projection après mesures. Une hauteur imposée donne des cases rectangulaires."""
    n = 2 if deux else 1
    fig, axes = plt.subplots(1, n, figsize=(largeur * CM, (hauteur or largeur / n * 0.80 + 1.4) * CM))
    axes = [axes] if n == 1 else list(axes)
    _grille(axes[0], m, False, "Exposition actuelle (estimation provisoire)" if deux else "", 9.5 if deux else 10.5, plat=bool(hauteur))
    axes[0].set_ylabel("Probabilité", fontsize=10, fontweight="bold")
    if deux:
        _grille(axes[1], m, True, "Risque résiduel projeté après mesures (hypothèse)", plat=bool(hauteur))
        axes[1].set_yticklabels([str(i) for i in range(1, 6)])
    seuils = [x["nom"] for x in m.ech["seuils"]]
    fig.legend([Rectangle((0, 0), 1, 1, facecolor="#" + STATUT_COUL[s], edgecolor=C["gris_clair"]) for s in seuils],
               [f"{x['nom']} ({x['min']} à {x['max']})" for x in m.ech["seuils"]], loc="lower center", ncol=4, frameon=False, fontsize=10 if deux else 9, bbox_to_anchor=(0.5, -0.03), columnspacing=1.2, handletextpad=0.5)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    return _sauver(fig, nom)


PRIO = {"P1": "accent", "P2": "petrole", "P3": "gris"}


def gantt(m: Modele, nom="gantt", largeur=24.5, hauteur=13.0, champs_cles=None):
    """Calendrier relatif à T0, date d'approbation du plan."""
    acts = sorted((a for a in m.actions if champs_cles is None or a["id"] in champs_cles), key=lambda a: (a["debut"], a["fin"], a["id"]))
    fig, ax = plt.subplots(figsize=(largeur * CM, hauteur * CM))
    x = _echelle
    for j in (0, 15, 30, 60, 90, 180, 270, 365):
        ax.plot([x(j)] * 2, [-0.7, len(acts) - 0.4], color=C["filet"], lw=0.8, zorder=0)
        ax.text(x(j), len(acts) - 0.3, "T0" if j == 0 else f"+{j} j", ha="center", va="bottom", fontsize=9.5, color=C["gris"])
    for i, a in enumerate(reversed(acts)):
        ax.barh(i, x(a["fin"]) - x(a["debut"]), left=x(a["debut"]), height=0.62, color=C[PRIO[a["priorite"]]], zorder=3)
        if a.get("jalon"):
            ax.plot(x(a["jalon"]), i, marker="D", color="white", markeredgecolor=C["encre"], ms=6, zorder=5)
        if a["id"] == "PAC-20":  # la revue se répète chaque trimestre
            ax.plot([x(j) for j in (180, 270, 365)], [i] * 3, marker="o", ls="", color=C["petrole"], ms=6, zorder=5)
    ax.set_yticks(range(len(acts)), [f"{a['priorite']} · {a['id']}  {a['intitule']}" for a in reversed(acts)], fontsize=9.5)
    ax.set_xlim(x(0) - 0.05, x(365) + 0.1)
    ax.set_ylim(-0.7, len(acts) + 0.5)
    ax.set_xticks([])
    ax.tick_params(length=0)
    ax.spines["bottom"].set_visible(False)
    fig.legend([Rectangle((0, 0), 1, 1, facecolor=C[PRIO[p]]) for p in PRIO] + [plt.Line2D([], [], marker="D", ls="", color="white", markeredgecolor=C["encre"], ms=6), plt.Line2D([], [], marker="o", ls="", color=C["petrole"], ms=6)],
               ["P1, à engager d’abord", "P2", "P3, suivi courant", "Fin du diagnostic d’accessibilité", "Revues trimestrielles suivantes"], loc="lower center", ncol=5, frameon=False, fontsize=9.5, bbox_to_anchor=(0.5, -0.035))
    return _sauver(fig, nom)


def _echelle(j: float) -> float:
    """Échelle par paliers : les trois premiers mois occupent la moitié de la largeur."""
    bornes = [(0, 0.0), (15, 1.0), (30, 2.0), (60, 3.3), (90, 4.6), (180, 6.3), (270, 7.7), (365, 9.0)]
    for (a, xa), (b, xb) in zip(bornes, bornes[1:]):
        if j <= b:
            return xa + (xb - xa) * (j - a) / (b - a)
    return bornes[-1][1]


def matrice_etats(m: Modele, nom="matrice_etats"):
    """Répartition des 22 critères dans la matrice globale."""
    from modele import MATRICE
    ordre = ["conforme", "partiel", "manquant", "non vérifiable"]
    n = {k: sum(1 for c in m.criteres if m.struct["criteres"][c]["matrice"] == k) for k in ordre}
    coul = {"conforme": "#" + STATUT_COUL["Faible"], "partiel": "#" + STATUT_COUL["Modéré"], "manquant": "#" + STATUT_COUL["Critique"], "non vérifiable": "#E3E8EA"}
    fig, ax = plt.subplots(figsize=(16.6 * CM, 2.6 * CM))
    g = 0
    for k in ordre:
        if n[k]:
            ax.barh(0, n[k], left=g, color=coul[k], edgecolor="white", lw=2, height=0.7)
            ax.text(g + n[k] / 2, 0, f"{n[k]}", ha="center", va="center", fontsize=13, fontweight="bold", color=C["encre"])
            ax.text(g + n[k] / 2, -0.5, MATRICE[k], ha="center", va="top", fontsize=10)
            g += n[k]
    ax.text(0, 0.5, f"Conforme : {n['conforme']} critère" + (", faute de consultation documentée" if not n["conforme"] else ""), fontsize=10, color=C["gris"], va="bottom")
    ax.set_xlim(0, 22)
    ax.set_ylim(-0.95, 0.85)
    ax.axis("off")
    return _sauver(fig, nom)


def tout(m: Modele) -> dict[str, object]:
    return {"champs": champs(m), "deficit": deficit(m), "criteres": criteres(m), "risques": risques(m), "risques_p": risques(m, "risques_p", False, 15.6, 7.3), "gantt": gantt(m),
            "gantt_p": gantt(m, "gantt_p", 17.0, 12.0), "etats": matrice_etats(m)}


if __name__ == "__main__":
    for k, v in tout(Modele()).items():
        print(k, v)
