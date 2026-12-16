# Copyright 2026 PLE harness contributors
# SPDX-License-Identifier: Apache-2.0
"""ple_engine.py - generic semi-rigid roof-diaphragm analysis engine (DIAPH-style).

A general, parameterised implementation of the analysis model that structural design
criteria of this family (EOR criteria section 9, "DIAPH-MT") prescribe:

  * a structured mesh of square elements of side H over the roof polygon; an element belongs
    to the diaphragm when its centroid lies inside the roof outline and outside roof openings;
  * each element is a 4-node orthotropic membrane carrying stress RESULTANTS
        Nx = EAx * eps_x,  Ny = EAy * eps_y,  Nxy = Ghat * gamma            [kip/ft]
    with Ghat = 12 * G' (G' the deck shear stiffness in kip/in) and EAx, EAy the smeared axial
    rigidity of the roof framing (girders one way, joists the other);
  * chord and collector members are two-node bars along the criteria lines, area A,
    E = 29,000 ksi, connected to the mesh nodes they pass through;
  * each precast pier is a spring attached at the perimeter node nearest its centroid, acting
    in the plane of its wall, with the cantilever stiffness of the criteria;
  * roof-level wall reactions are applied to the perimeter nodes of each wall line as
    consistent nodal loads, acting along the wall's outward normal.

Units: FEET and KIPS internally.  Displacements come out in feet; reported quantities are
converted at the boundary (unit shear in plf, deflection in inches).

All inputs come from ONE task-data dictionary `T` (extracted from the project documents by
the agent).  Nothing about a specific project is hard-coded here.
"""
from __future__ import annotations

import math

import numpy as np
from scipy.sparse import coo_matrix
from scipy.sparse.linalg import splu

# 2 x 2 Gauss points on the reference square
_GP = [(-1 / math.sqrt(3), -1 / math.sqrt(3)), (1 / math.sqrt(3), -1 / math.sqrt(3)),
       (1 / math.sqrt(3), 1 / math.sqrt(3)), (-1 / math.sqrt(3), 1 / math.sqrt(3))]


def _point_in_poly(x: float, y: float, poly) -> bool:
    inside = False
    n = len(poly)
    for i in range(n):
        x1, y1 = poly[i]
        x2, y2 = poly[(i + 1) % n]
        if (y1 > y) != (y2 > y):
            xin = x1 + (y - y1) * (x2 - x1) / (y2 - y1)
            if x < xin:
                inside = not inside
    return inside


class Mesh:
    """Structured diaphragm mesh of square elements of side H over a polygon with openings."""

    def __init__(self, poly, openings, H: float):
        self.H = float(H)
        self.poly = [tuple(p) for p in poly]
        self.openings = [dict(o) for o in openings]
        xs = [p[0] for p in self.poly]
        ys = [p[1] for p in self.poly]
        self.x0, self.x1 = min(xs), max(xs)
        self.y0, self.y1 = min(ys), max(ys)
        self.nx = int(round((self.x1 - self.x0) / H))
        self.ny = int(round((self.y1 - self.y0) / H))
        cells = []
        for j in range(self.ny):
            for i in range(self.nx):
                cx = self.x0 + (i + 0.5) * H
                cy = self.y0 + (j + 0.5) * H
                if not _point_in_poly(cx, cy, self.poly):
                    continue
                if any(o["x0"] < cx < o["x1"] and o["y0"] < cy < o["y1"] for o in self.openings):
                    continue
                cells.append((i, j))
        self.cells = cells
        nodes: dict = {}
        for (i, j) in cells:
            for (a, b) in ((i, j), (i + 1, j), (i + 1, j + 1), (i, j + 1)):
                if (a, b) not in nodes:
                    nodes[(a, b)] = len(nodes)
        self.node_id = nodes
        self.nnode = len(nodes)
        self.xy = np.zeros((self.nnode, 2))
        for (a, b), k in nodes.items():
            self.xy[k] = (self.x0 + a * H, self.y0 + b * H)
        self.elem = np.array([[nodes[(i, j)], nodes[(i + 1, j)],
                               nodes[(i + 1, j + 1)], nodes[(i, j + 1)]] for (i, j) in cells],
                             dtype=int)
        self.area = self.H * self.H

    def node_at(self, x: float, y: float):
        """The mesh node at (x, y), or the nearest one when the point is off-grid."""
        i = int(round((x - self.x0) / self.H))
        j = int(round((y - self.y0) / self.H))
        if (i, j) in self.node_id:
            return self.node_id[(i, j)]
        d = np.hypot(self.xy[:, 0] - x, self.xy[:, 1] - y)
        return int(np.argmin(d))

    def elem_centroids(self):
        return np.array([[self.x0 + (i + 0.5) * self.H, self.y0 + (j + 0.5) * self.H]
                         for (i, j) in self.cells])


def _b_matrix(xi, eta, H):
    """Strain-displacement matrix of the square Q4 element, rows (eps_x, eps_y, gamma)."""
    dN_dxi = np.array([-(1 - eta), (1 - eta), (1 + eta), -(1 + eta)]) / 4.0
    dN_deta = np.array([-(1 - xi), -(1 + xi), (1 + xi), (1 - xi)]) / 4.0
    J = H / 2.0
    dN_dx = dN_dxi / J
    dN_dy = dN_deta / J
    B = np.zeros((3, 8))
    for a in range(4):
        B[0, 2 * a] = dN_dx[a]
        B[1, 2 * a + 1] = dN_dy[a]
        B[2, 2 * a] = dN_dy[a]
        B[2, 2 * a + 1] = dN_dx[a]
    return B


class DiaphragmModel:
    """Assembles and solves the semi-rigid diaphragm for one design."""

    def __init__(self, mesh: Mesh, ghat_elem, ea_x: float, ea_y: float):
        self.mesh = mesh
        self.ghat = np.asarray(ghat_elem, dtype=float)
        self.ea_x = float(ea_x)
        self.ea_y = float(ea_y)
        self.ndof = 2 * mesh.nnode
        self.rows: list = []
        self.cols: list = []
        self.vals: list = []
        self.bars: list = []
        self.springs: list = []
        self._assemble_membrane()

    def _add(self, r, c, v):
        self.rows.append(r)
        self.cols.append(c)
        self.vals.append(v)

    def _assemble_membrane(self):
        H = self.mesh.H
        for e, nodes in enumerate(self.mesh.elem):
            D = np.diag([self.ea_x, self.ea_y, self.ghat[e]])
            Ke = np.zeros((8, 8))
            for (xi, eta) in _GP:
                B = _b_matrix(xi, eta, H)
                Ke += B.T @ D @ B * (H * H / 4.0)
            dofs = np.empty(8, dtype=int)
            for a in range(4):
                dofs[2 * a] = 2 * nodes[a]
                dofs[2 * a + 1] = 2 * nodes[a] + 1
            for a in range(8):
                for b in range(8):
                    if Ke[a, b] != 0.0:
                        self._add(int(dofs[a]), int(dofs[b]), float(Ke[a, b]))

    def add_bar(self, na: int, nb: int, direction: int, ea_over_l: float):
        da, db = 2 * na + direction, 2 * nb + direction
        self._add(da, da, ea_over_l)
        self._add(db, db, ea_over_l)
        self._add(da, db, -ea_over_l)
        self._add(db, da, -ea_over_l)
        self.bars.append((na, nb, direction, ea_over_l))

    def add_spring(self, node: int, direction: int, k: float):
        d = 2 * node + direction
        self._add(d, d, k)
        self.springs.append((node, direction, k))

    def factorize(self):
        K = coo_matrix((self.vals, (self.rows, self.cols)),
                       shape=(self.ndof, self.ndof)).tocsc()
        self.lu = splu(K)

    def solve(self, f: np.ndarray) -> np.ndarray:
        return self.lu.solve(f)

    def element_shear(self, u: np.ndarray) -> np.ndarray:
        H = self.mesh.H
        B = _b_matrix(0.0, 0.0, H)
        out = np.zeros(len(self.mesh.elem))
        for e, nodes in enumerate(self.mesh.elem):
            ue = np.empty(8)
            for a in range(4):
                ue[2 * a] = u[2 * nodes[a]]
                ue[2 * a + 1] = u[2 * nodes[a] + 1]
            out[e] = self.ghat[e] * float(B[2] @ ue)
        return out

    def bar_forces(self, u: np.ndarray) -> np.ndarray:
        out = np.zeros(len(self.bars))
        for b, (na, nb, d, eal) in enumerate(self.bars):
            out[b] = eal * (u[2 * nb + d] - u[2 * na + d])
        return out

    def spring_reactions(self, u: np.ndarray) -> np.ndarray:
        return np.array([k * u[2 * n + d] for (n, d, k) in self.springs])


def build_piers(T: dict) -> list:
    """Vertical legs of every panel, cantilever stiffness per the criteria.

    Legs narrower than limits.min_leg_ft are neglected.  Stiffness combines flexure and
    shear of a cantilever of height h over the full panel height.
    """
    out = []
    h_in = T["geometry"]["roof_z"] * 12.0
    E = T["materials"]["Ec_ksi"]
    G = E * T["materials"]["G_over_E"]
    for line_id, panels in T["panels"].items():
        for p in panels:
            edges = [p["s0"], p["s1"]]
            for o in p["openings"]:
                edges += [o[0], o[1]]
            edges = sorted(edges)
            segs = []
            for a, b in zip(edges, edges[1:]):
                mid = 0.5 * (a + b)
                if any(o[0] < mid < o[1] for o in p["openings"]):
                    continue
                segs.append((a, b))
            for k, (a, b) in enumerate(segs):
                w = b - a
                if w < T["limits"]["min_leg_ft"] - 1e-9:
                    continue
                L_in = w * 12.0
                t_in = float(p["t_in"])
                I = t_in * L_in ** 3 / 12.0
                A = t_in * L_in
                flex = h_in ** 3 / (3.0 * E * I)
                shear = 1.2 * h_in / (G * A)
                k_in = 1.0 / (flex + shear)
                top = p.get("top_z", T["geometry"]["roof_z"] + T["geometry"]["parapet_typ"])
                weight = (t_in / 12.0) * w * top * T["materials"]["panel_density_pcf"] / 1000.0
                out.append({"line": line_id, "panel": p["mark"],
                            "pier": f"{p['mark']}-{k + 1}" if len(segs) > 1 else p["mark"],
                            "s0": a, "s1": b, "width": w, "t_in": t_in,
                            "k_kip_per_in": k_in, "weight_kips": weight, "top_z": top})
    return out


def q_at(T: dict, z: float) -> float:
    """Velocity pressure at height z (used for patches ABOVE the roof deck)."""
    W = T["wind"]
    zz = max(z, 15.0)
    Kz = 2.01 * (zz / W["zg_ft"]) ** (2.0 / W["alpha"])
    return W["q_coeff"] * Kz * W["Kzt"] * W["Kd"] * W["Ke"] * W["V_mph"] ** 2


def line_loads(T: dict, az: int) -> dict:
    """Roof-level line load w(s) per wall line for a Case 1 wind from azimuth `az`.

    Patches span vertically between foundation and roof deck: a patch pressure p over area A
    with centroid z delivers p*A*zc/h to the roof deck (cantilever lever above the deck).
    Returns {line_id: [(s0, s1, w_kip_per_ft), ...]} at strength level, positive INWARD.
    """
    h = T["geometry"]["roof_z"]
    out: dict = {}
    for line in T["wall_lines"]:
        segs: dict = {}
        for patch in T["patches"][line["id"]]:
            cp = T["cp"][str(az)][patch["id"]]
            zc = 0.5 * (patch["z0"] + patch["z1"])
            dz = patch["z1"] - patch["z0"]
            q = T["wind"]["q_h"] if patch["kind"] == "wall" else q_at(T, patch["z1"])
            p = q * cp / 1000.0
            key = (patch["s0"], patch["s1"])
            segs[key] = segs.get(key, 0.0) + p * dz * zc / h
        out[line["id"]] = [(a, b, w) for (a, b), w in sorted(segs.items())]
    return out


class Design:
    """What the agent decided: a deck type per zone, a chord size per chord line,
    embed counts per panel, and the panels with a base tie-down assembly."""

    def __init__(self, deck: dict, chords: dict, embeds: dict, tiedowns):
        self.deck = dict(deck)
        self.chords = dict(chords)
        self.embeds = dict(embeds)
        self.tiedowns = set(tiedowns)

    def to_json(self) -> dict:
        return {"deck": self.deck, "chords": self.chords,
                "embeds": self.embeds, "tiedowns": sorted(self.tiedowns)}


class Analysis:
    """Builds and solves the diaphragm FE model for one Design at one refinement level."""

    def __init__(self, T: dict, design: Design, level: str | None = None):
        self.T = T
        self.d = design
        self.level = level or T["fe"]["grade_level"]
        self.H = T["fe"]["levels"][self.level]
        g = T["geometry"]
        self.mesh = Mesh(g["footprint"], [g["roof_opening"]], self.H)
        self.piers = build_piers(T)
        self._build()

    def _zone_of(self, x, y):
        for z in self.T["zones"]:
            if z["x0"] <= x <= z["x1"] and z["y0"] <= y <= z["y1"]:
                return z["id"]
        return None

    def _build(self):
        T = self.T
        dk = {d["code"]: d for d in T["deck_catalogue"]}
        cents = self.mesh.elem_centroids()
        ghat = np.zeros(len(cents))
        self.cap_plf = np.zeros(len(cents))
        self.elem_zone = []
        mech = T["geometry"]["mech_zone"]
        for e, (x, y) in enumerate(cents):
            zid = self._zone_of(x, y)
            self.elem_zone.append(zid)
            code = self.d.deck.get(zid)
            d = dk.get(code)
            if d is None:
                ghat[e] = 1e-3
                self.cap_plf[e] = 0.0
                continue
            f = T["deck"]["span_factor_4ft"] if (mech["x0"] <= x <= mech["x1"]
                                                 and mech["y0"] <= y <= mech["y1"]) else 1.0
            ghat[e] = 12.0 * d["G_kip_per_in"] * f
            self.cap_plf[e] = d["Sn_plf"] / T["deck"]["omega_d"]
        self.model = DiaphragmModel(self.mesh, ghat, T["fe"]["EA_x_kip_per_ft"],
                                    T["fe"]["EA_y_kip_per_ft"])
        ch = {c["code"]: c for c in T["chord_catalogue"]}
        self.bar_line = []
        self.bar_allow = []
        for cl in T["chord_lines"]:
            code = self.d.chords.get(cl["id"])
            c = ch.get(code)
            A = c["area_in2"] if c else 1e-4
            eal = T["materials"]["Es_ksi"] * A / self.H
            direction = 0 if cl["axis"] == "X" else 1
            s = cl["s0"]
            while s < cl["s1"] - 1e-9:
                if cl["axis"] == "X":
                    na = self.mesh.node_at(s, cl["const"])
                    nb = self.mesh.node_at(s + self.H, cl["const"])
                else:
                    na = self.mesh.node_at(cl["const"], s)
                    nb = self.mesh.node_at(cl["const"], s + self.H)
                self.model.add_bar(na, nb, direction, eal)
                self.bar_line.append(cl["id"])
                self.bar_allow.append((c["allow_t_kips"], c["allow_c_kips"]) if c else (0.0, 0.0))
                s += self.H
        self.bar_line = np.array(self.bar_line)
        lines = {l["id"]: l for l in T["wall_lines"]}
        for p in self.piers:
            line = lines[p["line"]]
            sc = 0.5 * (p["s0"] + p["s1"])
            if line["axis"] == "X":
                node = self.mesh.node_at(sc, line["const"])
                direction = 0
            else:
                node = self.mesh.node_at(line["const"], sc)
                direction = 1
            self.model.add_spring(node, direction, 12.0 * p["k_kip_per_in"])
        self.model.factorize()
        self.node_area = np.zeros(self.mesh.nnode)
        for nodes in self.mesh.elem:
            for n in nodes:
                self.node_area[n] += self.mesh.area / 4.0
        tot = self.node_area.sum()
        self.centroid = (float((self.mesh.xy[:, 0] * self.node_area).sum() / tot),
                         float((self.mesh.xy[:, 1] * self.node_area).sum() / tot))

    def _nodal_from_line(self, line, segs, f):
        """Consistent nodal loads on the perimeter nodes of a wall line."""
        H = self.H
        s0, s1 = line["s0"], line["s1"]
        nodes = []
        s = s0
        while s <= s1 + 1e-9:
            if line["axis"] == "X":
                nodes.append((s, self.mesh.node_at(s, line["const"])))
            else:
                nodes.append((s, self.mesh.node_at(line["const"], s)))
            s += H
        inward = (-line["normal"][0], -line["normal"][1])
        for k, (sk, nk) in enumerate(nodes):
            lo = nodes[k - 1][0] if k > 0 else sk
            hi = nodes[k + 1][0] if k + 1 < len(nodes) else sk
            total = 0.0
            for (a, b, w) in segs:
                for (p0, p1) in ((lo, sk), (sk, hi)):
                    if p1 <= p0:
                        continue
                    aa, bb = max(a, p0), min(b, p1)
                    if bb <= aa:
                        continue
                    far = p0 if p1 == sk else p1
                    span = abs(sk - far)
                    if span < 1e-12:
                        continue
                    h0 = 1.0 - abs(aa - sk) / span
                    h1 = 1.0 - abs(bb - sk) / span
                    total += w * 0.5 * (h0 + h1) * (bb - aa)
            f[2 * nk] += total * inward[0]
            f[2 * nk + 1] += total * inward[1]

    def load_vector(self, scenario: dict) -> np.ndarray:
        T = self.T
        f = np.zeros(self.model.ndof)
        segs = line_loads(T, scenario["az"])
        lines = {l["id"]: l for l in T["wall_lines"]}
        for lid, sg in segs.items():
            self._nodal_from_line(lines[lid], sg, f)
        if scenario["case"] == 2:
            f *= T["wind"]["case2_factor"]
            fx = float(f[0::2].sum())
            fy = float(f[1::2].sum())
            if abs(scenario["az"] % 180) < 1e-9:
                F, B = abs(fy), T["geometry"]["B_for_y_load"]
            else:
                F, B = abs(fx), T["geometry"]["B_for_x_load"]
            M_T = scenario["ecc"] * B * F
            cx, cy = self.centroid
            dx = self.mesh.xy[:, 0] - cx
            dy = self.mesh.xy[:, 1] - cy
            tx = -dy * self.node_area
            ty = dx * self.node_area
            m = float((dx * ty - dy * tx).sum())
            alpha = M_T / m if abs(m) > 1e-9 else 0.0
            f[0::2] += alpha * tx
            f[1::2] += alpha * ty
        return f

    def solve_all(self) -> dict:
        out = {}
        for sc in self.T["scenarios"]:
            f = self.load_vector(sc)
            out[sc["id"]] = {"u": self.model.solve(f), "f": f}
        return out

    def results(self, sc_id: str, u: np.ndarray) -> dict:
        T = self.T
        asd = T["wind"]["asd_factor"]
        q = self.model.element_shear(u) * asd
        bars = self.model.bar_forces(u) * asd
        reac = self.model.spring_reactions(u) * asd
        cents = self.mesh.elem_centroids()
        stations = {}
        for line in T["wall_lines"]:
            for frac in T["report_fractions"]:
                s = line["s0"] + frac * (line["s1"] - line["s0"])
                best, bq = None, 0.0
                for e, (x, y) in enumerate(cents):
                    if line["axis"] == "X":
                        if abs(abs(y - line["const"]) - self.H / 2.0) > 1e-6:
                            continue
                        d = abs(x - s)
                    else:
                        if abs(abs(x - line["const"]) - self.H / 2.0) > 1e-6:
                            continue
                        d = abs(y - s)
                    if best is None or d < best:
                        best, bq = d, q[e]
                stations[f"{line['id']}@{frac:.2f}"] = abs(bq) * 1000.0
        line_reac: dict = {}
        pier_demand: dict = {}
        pier_drift: dict = {}
        for i, p in enumerate(self.piers):
            line_reac[p["line"]] = line_reac.get(p["line"], 0.0) + reac[i]
            pier_demand[p["pier"]] = reac[i]
            node, direction, k = self.model.springs[i]
            pier_drift[p["pier"]] = abs(u[2 * node + direction]) * 12.0 * asd
        chord_force = {}
        chord_signed = {}
        for cl in T["chord_lines"]:
            m = self.bar_line == cl["id"]
            if m.any():
                bb = bars[m]
                chord_force[cl["id"]] = float(np.max(np.abs(bb)))
                chord_signed[cl["id"]] = (float(bb.max()), float(bb.min()))
            else:
                chord_force[cl["id"]] = 0.0
                chord_signed[cl["id"]] = (0.0, 0.0)
        defl = {}
        for direction, key in ((0, "X"), (1, "Y")):
            ks = np.array([k for (n, d, k) in self.model.springs if d == direction])
            us = np.array([u[2 * n + d] for (n, d, k) in self.model.springs if d == direction])
            if len(ks) == 0:
                defl[key] = 0.0
                continue
            ubar = float((ks * us).sum() / ks.sum())
            defl[key] = float(np.max(np.abs(u[direction::2] - ubar))) * 12.0 * asd
        sc = next(s for s in T["scenarios"] if s["id"] == sc_id)
        case_f = T["wind"]["case2_factor"] if sc["case"] == 2 else 1.0
        segs = line_loads(T, sc["az"])
        line_load = {}
        for lid, sg in segs.items():
            L = sum(b - a for a, b, _ in sg)
            tot = sum(w * (b - a) for a, b, w in sg)
            line_load[lid] = abs(tot / L) * 1000.0 * asd * case_f if L > 0 else 0.0
        return {"q": q, "bars": bars, "reac": reac, "stations": stations,
                "line_load": line_load,
                "line_reac": {k: abs(v) for k, v in line_reac.items()},
                "line_reac_signed": line_reac,
                "pier_demand": {k: abs(v) for k, v in pier_demand.items()},
                "pier_drift": pier_drift, "chord_force": chord_force,
                "chord_signed": chord_signed, "deflection": defl,
                "max_unit_shear_plf": float(np.max(np.abs(q))) * 1000.0}

    def analyse(self) -> dict:
        U = self.solve_all()
        return {sid: self.results(sid, U[sid]["u"]) for sid in U}

    def roof_line_load(self, az: int) -> dict:
        asd = self.T["wind"]["asd_factor"]
        segs = line_loads(self.T, az)
        out = {}
        for lid, sg in segs.items():
            L = sum(b - a for a, b, _ in sg)
            tot = sum(w * (b - a) for a, b, w in sg)
            out[lid] = tot / L * 1000.0 * asd if L > 0 else 0.0
        return out
