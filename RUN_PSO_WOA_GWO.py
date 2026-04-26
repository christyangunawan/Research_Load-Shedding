import sys
import os
import time
import numpy as np
import pandas as pd
import re

TARGET_GEN_TRIP = "DG_3"
EXCEL_OUTPUT = "33026_Comparison_Result_Breakdown_GEN3_PSOGWOWOA.xlsx"

# Parameter
SEARCH_AGENTS = 25
MAX_ITER = 50
DIMENSION = 33

USE_HARDCODED_TARGET = True
TARGET_DEFICIT_MW = 1.200

# Parameter PSO
W_MAX = 0.9
W_MIN = 0.4
C1_PSO = 2.0
C2_PSO = 2.0

W_V = 1000.0
W_P = 1000.0
PENALTY_FACTOR = 1e9

# Cons
VOLT_MIN = 0.95
VOLT_MAX = 1.05

VERSION_PYTHON = "3.12"
PATH_APP = r"C:\Program Files\DIgSILENT\PowerFactory 2024"
PATH_API = fr"{PATH_APP}\Python\{VERSION_PYTHON}"
PROJECT_NAME = "Import(1)"

if PATH_API not in sys.path: sys.path.append(PATH_API)
os.environ['PATH'] = PATH_APP + ";" + os.environ['PATH']

try:
    import powerfactory
except ImportError:
    print("Error: Module powerfactory not found.")
    exit()

app = powerfactory.GetApplication()
app.ActivateProject(PROJECT_NAME)
ldf = app.GetFromStudyCase("ComLdf")


def natural_keys(text):
    return [int(c) if c.isdigit() else c for c in re.split(r'(\d+)', text)]


# Load
raw_loads = app.GetCalcRelevantObjects("*.ElmLod")
all_loads = [obj for obj in raw_loads if obj.GetClassName() == "ElmLod"]
all_loads.sort(key=lambda x: natural_keys(x.GetAttribute("loc_name")))

# Bus
all_buses = app.GetCalcRelevantObjects("*.ElmTerm")
all_buses.sort(key=lambda x: natural_keys(x.GetAttribute("loc_name")))

# Gen
all_gens = app.GetCalcRelevantObjects("*.ElmSym") + app.GetCalcRelevantObjects("*.ElmGenstat")

# Cost Mapping & Zone Labeling
COST_MAP = []
ZONE_LABELS = []
for i in range(len(all_loads)):
    if 0 <= i <= 4:
        cost = 1000.0
        zone = "Zone 1"
    elif 5 <= i <= 16:
        cost = 50.0
        zone = "Zone 2"
    elif 17 <= i <= 23:
        cost = 200.0
        zone = "Zone 3"
    else:
        cost = 500.0
        zone = "Zone 4"
    COST_MAP.append(cost)
    ZONE_LABELS.append(zone)


def sigmoid(x):
    return 1.0 / (1.0 + np.exp(-x))


def get_voltage_array():
    return [b.GetAttribute("m:u") for b in all_buses]


def calculate_dynamic_deficit():
    total_load = sum([l.GetAttribute("plini") for l in all_loads if l.GetAttribute("outserv") == 0])
    total_gen = 0.0
    for g in all_gens:
        if g.GetAttribute("outserv") == 0:
            total_gen += g.GetAttribute("pgini")
    return max(0.0, total_load - total_gen)


def apply_contingency_and_reset():
    print("Resetting System & Applying Contingency")
    for l in all_loads: l.SetAttribute("outserv", 0)
    for g in all_gens: g.SetAttribute("outserv", 0)

    # Trip Logic
    target_obj = None
    for g in all_gens:
        if g.GetAttribute("loc_name") == TARGET_GEN_TRIP:
            target_obj = g
            break
    if not target_obj:
        alt_name = TARGET_GEN_TRIP.replace("_", " ")
        for g in all_gens:
            if g.GetAttribute("loc_name") == alt_name:
                target_obj = g
                break

    if target_obj:
        target_obj.SetAttribute("outserv", 1)
        print(f"      [SUCCESS] Generator '{target_obj.GetAttribute('loc_name')}' TRIPPED.")
    else:
        print(f"      [WARNING] Generator '{TARGET_GEN_TRIP}' NOT FOUND.")

    if USE_HARDCODED_TARGET:
        return TARGET_DEFICIT_MW
    else:
        return calculate_dynamic_deficit()


def calculate_fitness(position_continuous, min_shed_required):
    # 1. Decode to Binary
    probs = sigmoid(position_continuous)
    rand_vals = np.random.rand(len(position_continuous))
    binary_pattern = (rand_vals < probs).astype(int)

    # Reset loads first
    for l in all_loads: l.SetAttribute("outserv", 0)

    total_shed_mw = 0.0
    f_cost = 0.0

    # 2. Apply Pattern
    for i, load in enumerate(all_loads):
        state = int(binary_pattern[i])
        load.SetAttribute("outserv", state)
        if state == 1:
            mw = load.GetAttribute("plini")
            total_shed_mw += mw
            f_cost += mw * COST_MAP[i]

    # 3. Load Flow
    ldf.SetAttribute("iopt_net", 0)
    err = ldf.Execute()

    f_vdi = 0.0
    f_over = 0.0
    penalty = 0.0
    voltages = []
    min_v = 0.0

    if err != 0:
        penalty = PENALTY_FACTOR * 10
    else:
        voltages = get_voltage_array()
        if not voltages:
            penalty = PENALTY_FACTOR
        else:
            min_v = min(voltages)
            max_v = max(voltages)

            # Constraints
            if min_v < VOLT_MIN: penalty += PENALTY_FACTOR
            if max_v > VOLT_MAX: penalty += PENALTY_FACTOR

            if total_shed_mw < min_shed_required:
                diff = min_shed_required - total_shed_mw
                penalty += PENALTY_FACTOR * diff * 10

            # VDI (Voltage Deviation)
            sum_dev = sum([abs(v - 1.0) for v in voltages])
            f_vdi = sum_dev / len(voltages)

            # Overshedding
            excess = max(0.0, total_shed_mw - min_shed_required)
            f_over = excess

    # FINAL FITNESS
    fitness = f_cost + (W_V * f_vdi) + (W_P * f_over) + penalty

    return fitness, total_shed_mw, f_cost, min_v, voltages, binary_pattern


# Algorithm
class Optimizer:
    def __init__(self, algo_name, min_shed_mw):
        self.algo_name = algo_name
        self.min_shed_mw = min_shed_mw
        self.dim = len(all_loads)
        self.X = np.random.uniform(-5, 5, (SEARCH_AGENTS, self.dim))
        self.V = np.zeros((SEARCH_AGENTS, self.dim))

        self.P_best_pos = self.X.copy()
        self.P_best_score = np.full(SEARCH_AGENTS, float('inf'))

        # Variabel Umum / Leader Utama
        self.G_best_pos = np.zeros(self.dim)
        self.G_best_score = float('inf')

        # GWO Specific Variables (Alpha, Beta, Delta)
        self.Alpha_pos = np.zeros(self.dim)
        self.Alpha_score = float('inf')
        self.Beta_pos = np.zeros(self.dim)
        self.Beta_score = float('inf')
        self.Delta_pos = np.zeros(self.dim)
        self.Delta_score = float('inf')

        self.G_best_metrics = {}
        self.G_best_voltages = []
        self.G_best_pattern = np.zeros(self.dim)

        self.convergence_curve = []
        self.detailed_log = []

    def run(self):
        start_time = time.time()
        for t in range(MAX_ITER):
            a = 2.0 - t * (2.0 / MAX_ITER)
            w = W_MAX - t * ((W_MAX - W_MIN) / MAX_ITER)

            for i in range(SEARCH_AGENTS):
                self.X[i] = np.clip(self.X[i], -10, 10)

                # CALC FITNESS & GET PATTERN
                fit, mw, cost, vmin, v_prof, pattern = calculate_fitness(self.X[i], self.min_shed_mw)

                # Logging
                bin_str = "".join(map(str, pattern))
                shed_indices = [str(idx + 1) for idx, val in enumerate(pattern) if val == 1]
                shed_str = ", ".join(shed_indices) if shed_indices else "None"

                self.detailed_log.append({
                    "Iteration": t + 1, "Agent_ID": i + 1,
                    "Fitness": fit, "MW_Shedded": mw,
                    "Cost_USD": cost, "Min_Voltage": vmin,
                    "Shedded_Loads_List": shed_str,
                    "Binary_Pattern": bin_str
                })

                # Update P_best (PSO)
                if fit < self.P_best_score[i]:
                    self.P_best_score[i] = fit
                    self.P_best_pos[i] = self.X[i].copy()

                # Update Alpha, Beta, Delta (GWO) & G_best (Umum)
                if fit < self.Alpha_score:
                    self.Delta_score, self.Delta_pos = self.Beta_score, self.Beta_pos.copy()
                    self.Beta_score, self.Beta_pos = self.Alpha_score, self.Alpha_pos.copy()
                    self.Alpha_score, self.Alpha_pos = fit, self.X[i].copy()

                    self.G_best_score = fit
                    self.G_best_pos = self.X[i].copy()
                    self.G_best_metrics = {'MW': mw, 'Cost': cost, 'Vmin': vmin}
                    self.G_best_voltages = v_prof
                    self.G_best_pattern = pattern.copy()
                elif fit < self.Beta_score:
                    self.Delta_score, self.Delta_pos = self.Beta_score, self.Beta_pos.copy()
                    self.Beta_score, self.Beta_pos = fit, self.X[i].copy()
                elif fit < self.Delta_score:
                    self.Delta_score, self.Delta_pos = fit, self.X[i].copy()

            self.convergence_curve.append(self.G_best_score)
            print(
                f"[{self.algo_name}] Iter {t + 1}/{MAX_ITER} | J(X): {self.G_best_score:.2f} | Cost: ${self.G_best_metrics.get('Cost', 0):.1f}")

            # Position Update
            for i in range(SEARCH_AGENTS):
                if self.algo_name == "PSO":
                    r1, r2 = np.random.random(), np.random.random()
                    self.V[i] = (w * self.V[i]) + (C1_PSO * r1 * (self.P_best_pos[i] - self.X[i])) + (
                                C2_PSO * r2 * (self.G_best_pos - self.X[i]))
                    self.V[i] = np.clip(self.V[i], -5, 5)
                    self.X[i] += self.V[i]

                elif self.algo_name == "WOA":
                    p = np.random.random()
                    l = np.random.uniform(-1, 1)
                    b = 1
                    A = 2.0 * a * np.random.random() - a
                    C = 2.0 * np.random.random()

                    if p < 0.5:
                        if abs(A) < 1:  # Exploitation: Encircling
                            D = np.abs(C * self.G_best_pos - self.X[i])
                            self.X[i] = self.G_best_pos - A * D
                        else:  # Exploration: Search for Prey
                            rand_idx = np.random.randint(0, SEARCH_AGENTS)
                            X_rand = self.X[rand_idx].copy()
                            D = np.abs(C * X_rand - self.X[i])
                            self.X[i] = X_rand - A * D
                    else:  # Exploitation: Spiral Updating
                        D_prime = np.abs(self.G_best_pos - self.X[i])
                        self.X[i] = D_prime * np.exp(b * l) * np.cos(2 * np.pi * l) + self.G_best_pos

                elif self.algo_name == "GWO":
                    r1, r2 = np.random.random(self.dim), np.random.random(self.dim)
                    A1, C1 = 2.0 * a * r1 - a, 2.0 * r2
                    D_alpha = np.abs(C1 * self.Alpha_pos - self.X[i])
                    X1 = self.Alpha_pos - A1 * D_alpha

                    r1, r2 = np.random.random(self.dim), np.random.random(self.dim)
                    A2, C2 = 2.0 * a * r1 - a, 2.0 * r2
                    D_beta = np.abs(C2 * self.Beta_pos - self.X[i])
                    X2 = self.Beta_pos - A2 * D_beta

                    r1, r2 = np.random.random(self.dim), np.random.random(self.dim)
                    A3, C3 = 2.0 * a * r1 - a, 2.0 * r2
                    D_delta = np.abs(C3 * self.Delta_pos - self.X[i])
                    X3 = self.Delta_pos - A3 * D_delta

                    self.X[i] = (X1 + X2 + X3) / 3.0

        return self.G_best_metrics, self.convergence_curve, self.G_best_voltages, time.time() - start_time, self.detailed_log, self.G_best_pattern


if __name__ == "__main__":

    # 1. Base Case Calculation
    calc_target = apply_contingency_and_reset()
    print(f"   -> CALCULATED DEFICIT (TARGET): {calc_target:.4f} MW")

    if calc_target <= 0.001:
        print("\n[ERROR] Target Defisit 0 MW. Check Generator Name.")

    ldf.Execute()
    base_v = get_voltage_array()

    algorithms = ["PSO", "WOA", "GWO"]
    results_store = {}

    for algo in algorithms:
        print(f"\n---> Running: {algo}")
        curr_target = apply_contingency_and_reset()
        opt = Optimizer(algo, curr_target)
        metrics, curve, v_profile, duration, full_log, best_pat = opt.run()

        results_store[algo] = {
            "Metrics": metrics, "Curve": curve,
            "Voltage": v_profile, "Time": duration,
            "Detailed_Log": full_log, "Best_Pattern": best_pat
        }

    print(f"\n---> Exporting to {EXCEL_OUTPUT}...")

    # A. Create Summary DataFrame
    summary_data = []
    for algo in algorithms:
        m = results_store[algo]["Metrics"]
        summary_data.append({
            "Algorithm": algo, "Total_MW_Shed": m['MW'],
            "Total_Cost_USD": m['Cost'], "Min_Voltage_PU": m['Vmin'],
            "CPU_Time_Sec": results_store[algo]["Time"], "Target_Deficit_MW": calc_target
        })

    # Detailed Breakdown DataFrame
    breakdown_data = []
    for algo in algorithms:
        pattern = results_store[algo]["Best_Pattern"]
        algo_total_mw = 0
        algo_total_cost = 0

        for idx, is_shed in enumerate(pattern):
            if is_shed == 1:
                mw_val = all_loads[idx].GetAttribute("plini")
                cost_val = mw_val * COST_MAP[idx]
                load_name = all_loads[idx].GetAttribute("loc_name")

                breakdown_data.append({
                    "Algorithm": algo,
                    "Load_Name": load_name,
                    "Priority_Zone": ZONE_LABELS[idx],
                    "MW_Shed": mw_val,
                    "Cost_USD": cost_val
                })
                algo_total_mw += mw_val
                algo_total_cost += cost_val

        breakdown_data.append({
            "Algorithm": f"TOTAL ({algo})",
            "Load_Name": "---",
            "Priority_Zone": "---",
            "MW_Shed": algo_total_mw,
            "Cost_USD": algo_total_cost
        })
        breakdown_data.append({})

    # Write to Excel
    with pd.ExcelWriter(EXCEL_OUTPUT, engine='openpyxl') as writer:
        pd.DataFrame(summary_data).to_excel(writer, sheet_name='Summary', index=False)
        pd.DataFrame(breakdown_data).to_excel(writer, sheet_name='Best_Shedding_Details', index=False)

        conv_dict = {"Iteration": range(1, MAX_ITER + 1)}
        for algo in algorithms: conv_dict[algo] = results_store[algo]["Curve"]
        pd.DataFrame(conv_dict).to_excel(writer, sheet_name='Convergence', index=False)

        bus_names = [f"Bus {i + 1}" for i in range(len(base_v))]
        volt_dict = {"Bus_Name": bus_names, "Base_Case": base_v}
        for algo in algorithms:
            if len(results_store[algo]["Voltage"]) == len(bus_names):
                volt_dict[algo] = results_store[algo]["Voltage"]
        pd.DataFrame(volt_dict).to_excel(writer, sheet_name='Voltage_Profiles', index=False)

        for algo in algorithms:
            pd.DataFrame(results_store[algo]["Detailed_Log"]).to_excel(writer, sheet_name=f"Log_{algo}", index=False)

    print("DONE.")
    input("")