# -*- coding: utf-8 -*-
"""
Rule-based Baseline Policy
- 규칙 기반 차로변경 정책
- SAC와 비교를 위한 baseline
"""

import win32com.client as com
import os
import random
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import pickle
from datetime import datetime
from collections import Counter

# 한글 폰트 설정
plt.rc("font", family="Malgun Gothic")
plt.rcParams['axes.unicode_minus'] = False


# ==================== VISSIM 네트워크 로드 ====================
def load_network(network_path, inpx_name, layx_name):
    Vissim = com.Dispatch("Vissim.Vissim")
    filename = os.path.join(network_path, inpx_name)
    Vissim.LoadNet(filename, False)
    filename = os.path.join(network_path, layx_name)
    Vissim.LoadLayout(filename)
    for simRun in Vissim.Net.SimulationRuns:
        Vissim.Net.SimulationRuns.RemoveSimulationRun(simRun)
    print('VISSIM 네트워크 로드 완료')
    return Vissim


# ==================== 환경 클래스 ====================
class VissimEnv:
    def __init__(self, Vissim, link_no, type_car, type_ego, attributes,
                 setting_hdy, test_code, test_on=None):
        self.Vissim = Vissim
        self.link_no = link_no
        self.type_car = type_car
        self.type_ego = type_ego
        self.setting_hdy = setting_hdy
        self.test_code = test_code
        self.test_on = test_on[0] if test_on else False
        if self.test_on:
            self.initial_speed_list = test_on[1]
            self.initial_pos_list = test_on[2]
        self.att = attributes

        self.accel_lane_start = 0
        self.accel_lane_end = 220  # 현실적인 가속차로 길이
        self.accel_lane_length = self.accel_lane_end - self.accel_lane_start
        self.low_limit = 40 / 3.6
        self.high_limit = 120 / 3.6
        self.target_speed = 80 / 3.6
        self.min_safe_distance = 7
        self.max_acc = 2.0
        self.num_episode = 0
        self.termination_reason = None
        self.max_steps = 500

    def set_veh_df(self):
        AllVehs = self.Vissim.Net.Vehicles.GetMultipleAttributes(self.att)
        self.veh_df = pd.DataFrame(AllVehs, columns=self.att)
        if len(self.veh_df) < 7:
            self.vehicle_error = True
            self.pos_list = np.zeros(7)
            self.spd_list = np.zeros(7)
            self.length_list = np.ones(7) * 4.5
            self.no_list = np.zeros(7)
            return
        self.vehicle_error = False
        self.pos_list = self.veh_df["Pos"].values.astype(float)
        self.spd_list = self.veh_df["Speed"].values.astype(float) / 3.6
        self.length_list = self.veh_df["length"].values.astype(float)
        self.no_list = self.veh_df["No"].values

    def calculate_ttc(self, ego_idx, other_idx, is_front=True):
        ego_pos, ego_spd = self.pos_list[ego_idx], self.spd_list[ego_idx]
        other_pos, other_spd = self.pos_list[other_idx], self.spd_list[other_idx]
        if is_front:
            distance = other_pos - ego_pos - self.length_list[other_idx]
            relative_speed = ego_spd - other_spd
        else:
            distance = ego_pos - other_pos - self.length_list[ego_idx]
            relative_speed = other_spd - ego_spd
        if distance <= 0: return 0
        if relative_speed <= 0: return float('inf')
        return distance / relative_speed

    def get_min_ttc(self):
        ego_idx = 2
        ttc_list = []
        if self.pos_list[1] > self.pos_list[ego_idx]:
            ttc_list.append(self.calculate_ttc(ego_idx, 1, True))
        if self.pos_list[0] > self.pos_list[ego_idx]:
            ttc_list.append(self.calculate_ttc(ego_idx, 0, True))
        if self.pos_list[0] < self.pos_list[ego_idx]:
            ttc_list.append(self.calculate_ttc(ego_idx, 0, False))
        if self.pos_list[1] < self.pos_list[ego_idx]:
            ttc_list.append(self.calculate_ttc(ego_idx, 1, False))
        return min(ttc_list) if ttc_list else float('inf')

    def get_accel_lane_progress(self):
        return np.clip((self.pos_list[2] - self.accel_lane_start) / self.accel_lane_length, 0, 1)

    def is_crash(self):
        return (self.spacing_pair["spacing6_3"] <= self.min_safe_distance or
                self.spacing_pair["spacing3_7"] <= self.min_safe_distance or
                self.spacing_pair["spacing4_1"] <= self.min_safe_distance or
                self.spacing_pair["spacing1_2"] <= self.min_safe_distance or
                self.spacing_pair["spacing2_5"] <= self.min_safe_distance)

    def spd_chk(self):
        return (self.spd_list[2] <= self.low_limit or self.spd_list[2] >= self.high_limit or
                self.spd_list[0] <= self.low_limit or self.spd_list[0] >= self.high_limit or
                self.spd_list[1] <= self.low_limit or self.spd_list[1] >= self.high_limit)

    def set_gap_pair(self):
        pos = self.pos_list
        self.spacing_pair = {
            "spacing1_2": pos[1] - pos[0], "spacing2_5": pos[4] - pos[1],
            "spacing4_1": pos[0] - pos[3], "spacing6_3": pos[2] - pos[5],
            "spacing3_7": pos[6] - pos[2], "spacing1_3": pos[2] - pos[0],
            "spacing3_2": pos[1] - pos[2]
        }
        self.r_spacing_pair = {
            "r_spacing3_1": pos[0] - pos[2], "r_spacing3_2": pos[1] - pos[2],
            "r_spacing3_4": pos[3] - pos[2], "r_spacing3_5": pos[4] - pos[2],
            "r_spacing3_6": pos[5] - pos[2], "r_spacing3_7": pos[6] - pos[2]
        }

    def get_state(self):
        """
        State 구조 (25차원):
        [0:6]   r_spacing: 자차 기준 상대 위치 (veh0, veh1, veh3, veh4, veh5, veh6)
        [6:10]  r_spd: 자차 기준 상대 속도 (veh0, veh1, veh5, veh6)
        [10:17] spacing: 차량 쌍 간격 (1_2, 2_5, 4_1, 6_3, 3_7, 1_3, 3_2)
        [17:24] spd: 각 차량 속도 (7대)
        [24]    remain: 가속차로 잔여거리
        """
        self.set_gap_pair()
        r_spacing = np.array([
            self.r_spacing_pair["r_spacing3_1"],  # veh0 상대위치
            self.r_spacing_pair["r_spacing3_2"],  # veh1 상대위치
            self.r_spacing_pair["r_spacing3_4"],
            self.r_spacing_pair["r_spacing3_5"],
            self.r_spacing_pair["r_spacing3_6"],
            self.r_spacing_pair["r_spacing3_7"]
        ])
        r_spd = np.array([
            self.spd_list[2] - self.spd_list[0],
            self.spd_list[2] - self.spd_list[1],
            self.spd_list[2] - self.spd_list[5],
            self.spd_list[2] - self.spd_list[6]
        ])
        spacing = np.array(list(self.spacing_pair.values()))
        remain = self.accel_lane_end - float(self.veh_df.iloc[2]["Pos"])
        return np.concatenate([r_spacing, r_spd, spacing, self.spd_list, [remain]])

    def veh_setting(self):
        self.Vissim.Simulation.RunSingleStep()
        self.n_step = 0
        self.termination_reason = None

        test_code = self.test_code if self.test_code != 999 else random.randint(0, 2)
        veh1_pos = random.uniform(self.setting_hdy[1] + 5, 180 - self.setting_hdy[1] * 2)
        veh2_pos = veh1_pos + random.uniform(self.setting_hdy[0], self.setting_hdy[1])

        if test_code == 2: ego_pos = random.uniform(veh1_pos, veh2_pos)
        elif test_code == 0: ego_pos = random.uniform(veh2_pos - 4, veh2_pos)
        else: ego_pos = random.uniform(veh1_pos, veh1_pos + 4)

        veh4_pos = random.uniform(veh1_pos - self.setting_hdy[1], veh1_pos - self.setting_hdy[0])
        veh5_pos = random.uniform(veh2_pos + self.setting_hdy[0], 185)
        veh6_pos = random.uniform(ego_pos - self.setting_hdy[1], ego_pos - self.setting_hdy[0])
        veh7_pos = random.uniform(ego_pos + self.setting_hdy[0], 185)

        des_speed_list = [random.uniform(78, 88) for _ in range(7)]
        pos_list = [veh1_pos, veh2_pos, ego_pos, veh4_pos, veh5_pos, veh6_pos, veh7_pos]

        if not self.test_on:
            self.initial_pos_list = pos_list
            self.initial_speed_list = des_speed_list

        for i, pos in enumerate(pos_list):
            lane = 2 if i in [0, 1, 3, 4] else 1
            vtype = self.type_ego if i == 2 else self.type_car
            self.Vissim.Net.Vehicles.AddVehicleAtLinkPosition(vtype, self.link_no, lane, pos, des_speed_list[i], True)

    def reset(self):
        self.vehicle_error = False
        if self.num_episode > 0:
            for i in range(7):
                try: self.Vissim.Net.Vehicles.RemoveVehicle(i + 1 + (7 * (self.num_episode - 1)))
                except: pass
        self.veh_setting()
        self.set_veh_df()
        self.num_episode += 1

        if self.vehicle_error:
            return np.zeros(25)
        return self.get_state()

    def step(self, action, target_lane=2):
        self.n_step += 1

        try:
            # 가속 제어 적용
            ego_acc = action[0]     # ego 가속
            veh0_acc = action[1]    # veh0 가속
            veh1_acc = action[2]    # veh1 가속

            # Ego 속도 제어
            current_ego_spd = self.spd_list[2] * 3.6  # m/s → km/h
            new_ego_spd = np.clip(current_ego_spd + ego_acc * 5, 40, 120)  # 5km/h 스케일
            self.Vissim.Net.Vehicles.ItemByKey(self.no_list[2]).SetAttValue("DesSpeed", new_ego_spd)

            # veh0 (본선 차량) 속도 제어
            current_veh0_spd = self.spd_list[0] * 3.6
            new_veh0_spd = np.clip(current_veh0_spd + veh0_acc * 5, 40, 120)
            self.Vissim.Net.Vehicles.ItemByKey(self.no_list[0]).SetAttValue("DesSpeed", new_veh0_spd)

            # veh1 (본선 차량) 속도 제어
            current_veh1_spd = self.spd_list[1] * 3.6
            new_veh1_spd = np.clip(current_veh1_spd + veh1_acc * 5, 40, 120)
            self.Vissim.Net.Vehicles.ItemByKey(self.no_list[1]).SetAttValue("DesSpeed", new_veh1_spd)

            # 차로변경 결정 적용
            do_lc = action[3] > 0.5
            if do_lc:
                self.Vissim.Net.Vehicles.ItemByKey(self.no_list[2]).SetAttValue("DesLane", target_lane)
        except:
            pass

        self.Vissim.Simulation.RunSingleStep()
        self.set_veh_df()

        if hasattr(self, 'vehicle_error') and self.vehicle_error:
            self.termination_reason = "vehicle_error"
            return np.zeros(25), 0, True, {}

        state = self.get_state()
        terminated, lc_success = False, False

        if self.is_crash():
            terminated, self.termination_reason = True, "crash"
        elif self.spd_chk():
            terminated, self.termination_reason = True, "limit_spd"
        elif self.pos_list[2] > self.accel_lane_end:
            terminated, self.termination_reason = True, "merge_fail"
        elif self.n_step >= self.max_steps:
            terminated, self.termination_reason = True, "timeout"
        elif self.r_spacing_pair['r_spacing3_4'] > 0 or self.r_spacing_pair['r_spacing3_5'] < 0:
            terminated, self.termination_reason = True, "position_error"

        if do_lc and not terminated:
            try:
                lane = str(self.Vissim.Net.Vehicles.ItemByKey(self.no_list[2]).AttValue("Lane"))
                if "-2" in lane:
                    terminated, lc_success, self.termination_reason = True, True, "LC_complete"
                    for i in range(7):
                        try: self.Vissim.Net.Vehicles.ItemByKey(self.no_list[i]).SetAttValue("DesSpeed", self.initial_speed_list[i])
                        except: pass
                    try: self.Vissim.Net.Vehicles.ItemByKey(self.no_list[2]).SetAttValue("DesLane", None)
                    except: pass
            except: pass

        return state, 0, terminated, {'lc_success': lc_success}

    def stop(self):
        self.Vissim.Simulation.Stop()


# ==================== Rule-based Policy ====================
class RuleBasedPolicy:
    """
    규칙 기반 차로변경 정책

    규칙:
    1. 본선 전방 차량(veh0 또는 veh1)과의 갭이 충분해야 함
    2. 본선 후방 차량과의 갭이 충분해야 함
    3. TTC가 안전 수준이어야 함
    4. 본선 속도에 맞춰 가속/감속 (속도 매칭)
    """

    def __init__(self, gap_front_threshold=25, gap_rear_threshold=20, ttc_threshold=1.5):
        self.gap_front_threshold = gap_front_threshold  # 전방 갭 기준 (m)
        self.gap_rear_threshold = gap_rear_threshold    # 후방 갭 기준 (m)
        self.ttc_threshold = ttc_threshold              # TTC 기준 (초)
        self.target_speed = 80 / 3.6  # 목표 속도 (m/s)

    def select_action(self, state, env):
        """
        State 구조:
        [0]  r_spacing3_1: veh0 상대위치 (양수면 veh0이 앞에)
        [1]  r_spacing3_2: veh1 상대위치 (양수면 veh1이 앞에)
        [6]  r_spd_veh0: ego - veh0 상대속도
        [7]  r_spd_veh1: ego - veh1 상대속도
        [17:24] spd_list: 각 차량 속도
        [24] remain: 가속차로 잔여거리
        """

        # 상태에서 정보 추출
        r_spacing_veh0 = state[0]  # veh0 상대위치 (양수=앞, 음수=뒤)
        r_spacing_veh1 = state[1]  # veh1 상대위치 (양수=앞, 음수=뒤)
        ego_speed = state[19]       # ego 속도 (m/s)
        veh0_speed = state[17]      # veh0 속도
        veh1_speed = state[18]      # veh1 속도
        remain = state[24]          # 가속차로 잔여거리

        # ==================== 1. 가속 제어 ====================
        # 본선 평균 속도 계산
        mainline_avg_speed = (veh0_speed + veh1_speed) / 2

        # 속도 차이에 따른 가속 결정
        speed_diff = mainline_avg_speed - ego_speed  # 양수면 ego가 느림

        if speed_diff > 5 / 3.6:  # 본선보다 5km/h 이상 느리면
            ego_acc = 0.8  # 강하게 가속
        elif speed_diff > 2 / 3.6:  # 2km/h 이상 느리면
            ego_acc = 0.4  # 약하게 가속
        elif speed_diff < -5 / 3.6:  # 본선보다 5km/h 이상 빠르면
            ego_acc = -0.5  # 감속
        elif speed_diff < -2 / 3.6:  # 2km/h 이상 빠르면
            ego_acc = -0.2  # 약하게 감속
        else:
            ego_acc = 0.0  # 속도 유지

        # 전방 차량이 가까우면 감속
        if r_spacing_veh0 > 0 and r_spacing_veh0 < 15:  # 전방 15m 이내
            ego_acc = min(ego_acc, -0.3)
        elif r_spacing_veh1 > 0 and r_spacing_veh1 < 15:
            ego_acc = min(ego_acc, -0.3)

        # ==================== 2. 주변차 제어 ====================
        # 갭 확보를 위한 주변차 가속 제어
        veh0_acc = 0.0
        veh1_acc = 0.0

        # veh0이 ego 뒤에 있고 간격이 좁으면 → veh0 감속
        if r_spacing_veh0 < 0 and abs(r_spacing_veh0) < 20:
            veh0_acc = -0.3

        # veh1이 ego 앞에 있고 간격이 좁으면 → veh1 가속
        if r_spacing_veh1 > 0 and r_spacing_veh1 < 20:
            veh1_acc = 0.3

        # ==================== 3. 차로변경 결정 ====================
        # 본선 전방/후방 차량 판단
        if r_spacing_veh0 > 0:
            gap_front = r_spacing_veh0
            gap_rear = -r_spacing_veh1 if r_spacing_veh1 < 0 else 50
        else:
            gap_rear = -r_spacing_veh0
            gap_front = r_spacing_veh1 if r_spacing_veh1 > 0 else 50

        # TTC 계산
        min_ttc = env.get_min_ttc()

        # 규칙 적용
        safe_gap_front = gap_front >= self.gap_front_threshold
        safe_gap_rear = gap_rear >= self.gap_rear_threshold
        safe_ttc = min_ttc >= self.ttc_threshold

        # 속도 매칭 확인
        speed_matched = abs(ego_speed - mainline_avg_speed) < 5 / 3.6  # 5km/h 이내

        # 가속차로 잔여거리가 적으면 더 적극적으로 차로변경
        urgent = remain < 50

        if urgent:
            # 긴급 상황: 기준 완화
            do_lane_change = (gap_front >= 15 and gap_rear >= 10 and min_ttc >= 0.8)
        else:
            # 일반 상황: 모든 조건 충족 시 차로변경
            do_lane_change = safe_gap_front and safe_gap_rear and safe_ttc and speed_matched

        lane_change_action = 1.0 if do_lane_change else -1.0

        return np.array([ego_acc, veh0_acc, veh1_acc, lane_change_action])


# ==================== 평가 함수 ====================
def evaluate_policy(env, policy, num_episodes=500, save_path='.'):
    """규칙 기반 정책 평가"""

    results = {
        'rewards': [],
        'steps': [],
        'results': [],
        'min_ttc': [],
        'final_progress': []
    }

    print("\n" + "="*60)
    print(f"Rule-based Policy 평가 시작 ({num_episodes} 에피소드)")
    print("="*60)

    for ep in range(1, num_episodes + 1):
        state = env.reset()
        ep_steps = 0
        done = False
        min_ttc_episode = float('inf')

        while not done:
            action = policy.select_action(state, env)
            next_state, _, done, info = env.step(action)

            # TTC 기록
            current_ttc = env.get_min_ttc()
            if current_ttc < min_ttc_episode:
                min_ttc_episode = current_ttc

            state = next_state
            ep_steps += 1

        # 결과 기록
        lc_success = info.get('lc_success', False)
        results['rewards'].append(100 if lc_success else -100)  # 단순화된 보상
        results['steps'].append(ep_steps)
        results['results'].append(env.termination_reason)
        results['min_ttc'].append(min_ttc_episode)
        results['final_progress'].append(env.get_accel_lane_progress())

        if ep % 50 == 0:
            sr = sum(1 for r in results['results'][-50:] if r == 'LC_complete') / 50 * 100
            print(f"Ep {ep}/{num_episodes} | 성공률(최근50): {sr:.1f}%")

    # 결과 저장
    with open(os.path.join(save_path, 'rule_based_results.pkl'), 'wb') as f:
        pickle.dump(results, f)

    return results


# ==================== 시각화 함수 ====================
def plot_results(results, save_path):
    """결과 시각화"""
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 성공률 추세
    ax = axes[0, 0]
    success = [1 if r == 'LC_complete' else 0 for r in results['results']]
    sr = pd.Series(success).rolling(50).mean() * 100
    ax.plot(sr, color='green', linewidth=2)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Success Rate (%)')
    ax.set_title('Rule-based Policy - 성공률 (MA50)')
    ax.set_ylim(0, 105)
    ax.grid(True, alpha=0.3)

    # 에피소드 길이
    ax = axes[0, 1]
    ax.plot(results['steps'], alpha=0.3, color='blue')
    if len(results['steps']) >= 50:
        ma = pd.Series(results['steps']).rolling(50).mean()
        ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Steps')
    ax.set_title('에피소드 길이')
    ax.grid(True, alpha=0.3)

    # 종료 원인 분포
    ax = axes[1, 0]
    counts = Counter(results['results'])
    colors = ['green' if k == 'LC_complete' else 'red' for k in counts.keys()]
    bars = ax.bar(counts.keys(), counts.values(), color=colors)
    ax.set_xlabel('Termination Reason')
    ax.set_ylabel('Count')
    ax.set_title('종료 원인 분포')
    plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')

    for bar, count in zip(bars, counts.values()):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height(),
               str(count), ha='center', va='bottom', fontsize=9)

    # 합류 위치 분포 (성공 에피소드만)
    ax = axes[1, 1]
    success_progress = [p for p, r in zip(results['final_progress'], results['results']) if r == 'LC_complete']
    if success_progress:
        ax.hist(success_progress, bins=20, color='green', alpha=0.7, edgecolor='black')
        ax.axvline(x=np.mean(success_progress), color='red', linestyle='--',
                   linewidth=2, label=f'Mean: {np.mean(success_progress):.2f}')
        ax.legend()
    ax.set_xlabel('Merge Position (% of accel lane)')
    ax.set_ylabel('Count')
    ax.set_title('합류 위치 분포 (성공 에피소드)')
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'rule_based_results.png'), dpi=150)
    plt.close()

    print(f"\n시각화 저장: {os.path.join(save_path, 'rule_based_results.png')}")


def save_report(results, save_path):
    """결과 리포트 저장"""
    total = len(results['results'])
    success_count = sum(1 for r in results['results'] if r == 'LC_complete')
    crash_count = sum(1 for r in results['results'] if r == 'crash')
    merge_fail_count = sum(1 for r in results['results'] if r == 'merge_fail')

    success_progress = [p for p, r in zip(results['final_progress'], results['results']) if r == 'LC_complete']
    success_ttc = [t for t, r in zip(results['min_ttc'], results['results']) if r == 'LC_complete' and t < 10]

    report = []
    report.append("="*60)
    report.append("Rule-based Baseline Policy 결과 리포트")
    report.append("="*60)
    report.append(f"\n총 에피소드: {total}")
    report.append(f"\n[성능 지표]")
    report.append(f"  성공률: {success_count/total*100:.2f}% ({success_count}/{total})")
    report.append(f"  충돌률: {crash_count/total*100:.2f}% ({crash_count}/{total})")
    report.append(f"  합류실패율: {merge_fail_count/total*100:.2f}% ({merge_fail_count}/{total})")
    report.append(f"  평균 에피소드 길이: {np.mean(results['steps']):.2f}")

    if success_progress:
        report.append(f"\n[성공 에피소드 분석]")
        report.append(f"  평균 합류 위치: {np.mean(success_progress)*100:.1f}%")
        report.append(f"  평균 최소 TTC: {np.mean(success_ttc):.2f}초")

    report.append(f"\n[정책 파라미터]")
    report.append(f"  전방 갭 기준: 25m")
    report.append(f"  후방 갭 기준: 20m")
    report.append(f"  TTC 기준: 1.5초")
    report.append(f"  긴급 상황 기준: 잔여거리 50m 이하")

    report.append("\n" + "="*60)

    report_text = "\n".join(report)

    with open(os.path.join(save_path, 'rule_based_report.txt'), 'w', encoding='utf-8') as f:
        f.write(report_text)

    print(report_text)


# ==================== 메인 함수 ====================
def main():
    network_path = r'D:\D바탕화면\2025.09_석사4기 수업\강화학습\개인연구\RL'
    save_base = r'D:\D바탕화면\2025.09_석사4기 수업\강화학습\개인연구\RL\new project'

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    save_path = os.path.join(save_base, f'baseline_rule_{timestamp}')
    os.makedirs(save_path, exist_ok=True)

    att = ('Simsec', 'No', 'Speed', "DesSpeed", "Pos", "OrientationAngle", "length",
           'Spacing', "Acceleration", "Lane\\Link", "Lane", 'DistTravTot',
           "TmInNetTot", "VehType", "done", "DesLane")

    num_episodes = 500  # baseline은 학습 없으므로 500 에피소드만

    print("="*60)
    print("Rule-based Baseline Policy 평가")
    print(f"에피소드: {num_episodes}")
    print(f"결과 저장 경로: {save_path}")
    print("="*60)

    # VISSIM 로드
    Vissim = load_network(network_path, 'LC_test.inpx', 'LC_test.layx')
    env = VissimEnv(Vissim, 1, 100, 640, att, [27, 55], 999)
    env.stop()

    # 규칙 기반 정책 생성
    policy = RuleBasedPolicy(
        gap_front_threshold=25,  # 전방 갭 25m 이상
        gap_rear_threshold=20,   # 후방 갭 20m 이상
        ttc_threshold=1.5        # TTC 1.5초 이상
    )

    # 평가
    results = evaluate_policy(env, policy, num_episodes, save_path)

    # 시각화 및 리포트
    plot_results(results, save_path)
    save_report(results, save_path)

    env.stop()

    print(f"\n결과 저장 위치: {save_path}")


if __name__ == "__main__":
    main()
