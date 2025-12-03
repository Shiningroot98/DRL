# -*- coding: utf-8 -*-
"""
SAC 상세 학습 스크립트
- 3000 에피소드 학습
- 상세한 로깅 및 다양한 시각화
- 체크포인트 저장
"""

import win32com.client as com
import os
import random
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import pickle
import csv
import json
from datetime import datetime
from collections import deque, Counter

import torch
import torch.nn as nn
import torch.nn.functional as F
import torch.optim as optim
from torch.distributions import Normal

# 한글 폰트 설정
plt.rc("font", family="Malgun Gothic")
plt.rcParams['axes.unicode_minus'] = False

device = torch.device("cuda:0" if torch.cuda.is_available() else "cpu")
print(f"Using device: {device}")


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
        self.ttc_critical = 0.5
        self.ttc_warning = 1.0
        self.ttc_caution = 1.5
        self.ttc_safe = 2.0
        self.max_acc = 2.0
        self.state_dim = 25
        self.action_dim = 4
        self.num_episode = 0
        self.termination_reason = None
        self.low_speed_duration = 0
        self.low_speed_threshold = 10 / 3.6
        self.low_speed_time_limit = 20
        self.prev_ego_pos = 0
        self.max_steps = 500

        # 에피소드별 상세 기록
        self.episode_ttc_min = float('inf')
        self.episode_speed_diffs = []
        self.episode_actions = []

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
        if self.pos_list[6] > self.pos_list[ego_idx]:
            ttc_list.append(self.calculate_ttc(ego_idx, 6, True))
        if self.pos_list[5] < self.pos_list[ego_idx]:
            ttc_list.append(self.calculate_ttc(ego_idx, 5, False))
        return min(ttc_list) if ttc_list else float('inf')

    def get_accel_lane_progress(self):
        return np.clip((self.pos_list[2] - self.accel_lane_start) / self.accel_lane_length, 0, 1)

    def get_mainline_avg_speed(self):
        return np.mean([self.spd_list[0], self.spd_list[1], self.spd_list[3], self.spd_list[4]])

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
        self.spacing_list = np.array(list(self.spacing_pair.values()))
        self.r_spacing_list = np.array(list(self.r_spacing_pair.values()))

    def set_relative_spd(self):
        spd = self.spd_list
        self.r_spd_list = np.array([spd[2]-spd[0], spd[2]-spd[1], spd[2]-spd[5], spd[2]-spd[6]])

    def get_state(self):
        self.set_gap_pair()
        self.set_relative_spd()
        remain = self.accel_lane_end - float(self.veh_df.iloc[2]["Pos"])
        return np.concatenate([self.r_spacing_list, self.r_spd_list, self.spacing_list, self.spd_list, [remain]])

    def veh_setting(self):
        self.Vissim.Simulation.RunSingleStep()
        self.n_step = 0
        self.termination_reason = None
        self.low_speed_duration = 0
        self.episode_ttc_min = float('inf')
        self.episode_speed_diffs = []
        self.episode_actions = []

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

        self.prev_ego_pos = ego_pos
        self.initial_ego_pos = ego_pos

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

    def apply_acceleration(self, veh_no, acc_normalized):
        try:
            acc = acc_normalized * self.max_acc
            current = self.Vissim.Net.Vehicles.ItemByKey(self.no_list[veh_no]).AttValue("Speed")
            new_speed = max(self.low_limit*3.6+5, min(self.high_limit*3.6-5, current + acc*3.6))
            self.Vissim.Net.Vehicles.ItemByKey(self.no_list[veh_no]).SetAttValue("DesSpeed", new_speed)
            self.Vissim.Net.Vehicles.ItemByKey(self.no_list[veh_no]).SetAttValue("Speed", new_speed)
        except:
            pass

    def calculate_reward(self, terminated, lc_success):
        reward = 0
        reward_info = {}
        ego_speed, ego_pos = self.spd_list[2], self.pos_list[2]
        progress = self.get_accel_lane_progress()
        mainline_speed = self.get_mainline_avg_speed()
        min_ttc = self.get_min_ttc()

        # 에피소드 통계 기록
        if min_ttc < self.episode_ttc_min:
            self.episode_ttc_min = min_ttc
        speed_diff = abs(ego_speed - mainline_speed) * 3.6
        self.episode_speed_diffs.append(speed_diff)

        if terminated:
            if lc_success:
                base_reward = 100 + 50 * (1 - self.n_step / self.max_steps)
                reward += base_reward
                reward_info['success_base'] = base_reward

                if progress <= 0.6:
                    reward += 20
                    reward_info['early_merge'] = 20
                elif progress <= 0.8:
                    reward += 30
                    reward_info['optimal_merge'] = 30
                elif progress <= 0.9:
                    reward += 10
                    reward_info['late_merge'] = 10
                else:
                    reward -= 30
                    reward_info['very_late_merge'] = -30

                if speed_diff < 5:
                    reward += 20
                    reward_info['perfect_speed'] = 20
                elif speed_diff < 10:
                    reward += 10
                    reward_info['good_speed'] = 10

            elif self.termination_reason == 'crash':
                reward -= 200
                reward_info['crash'] = -200
            elif self.termination_reason == 'merge_fail':
                reward -= 200
                reward_info['merge_fail'] = -200
            elif self.termination_reason in ['limit_spd', 'timeout']:
                reward -= 100
                reward_info['violation'] = -100

        # TTC 기반 안전 보상
        if min_ttc < self.ttc_critical:
            reward -= 10
            reward_info['ttc_critical'] = -10
        elif min_ttc < self.ttc_warning:
            penalty = -2 * (self.ttc_warning - min_ttc)
            reward += penalty
            reward_info['ttc_warning'] = penalty
        elif min_ttc < self.ttc_caution:
            penalty = -0.5 * (self.ttc_caution - min_ttc)
            reward += penalty
            reward_info['ttc_caution'] = penalty
        elif min_ttc > self.ttc_safe:
            reward += 1.0
            reward_info['ttc_safe'] = 1.0

        # 효율성 보상
        if not terminated:
            progress_dist = ego_pos - self.prev_ego_pos
            if progress_dist > 0:
                prog_reward = 0.5 * progress_dist
                reward += prog_reward
                reward_info['progress'] = prog_reward
            if speed_diff > 20:
                penalty = -0.2 * (speed_diff - 20)
                reward += penalty
                reward_info['speed_penalty'] = penalty
            if ego_speed < self.low_speed_threshold:
                self.low_speed_duration += 1
                if self.low_speed_duration >= self.low_speed_time_limit:
                    reward -= 1
                    reward_info['low_speed'] = -1
            else:
                self.low_speed_duration = 0

        self.prev_ego_pos = ego_pos
        return reward, reward_info

    def step(self, action, target_lane=2):
        self.n_step += 1
        self.episode_actions.append(action.copy())

        try:
            self.apply_acceleration(2, action[0])
            if abs(action[1]) > 0.3: self.apply_acceleration(0, action[1])
            if abs(action[2]) > 0.3: self.apply_acceleration(1, action[2])

            do_lc = action[3] > 0.5
            if do_lc:
                self.Vissim.Net.Vehicles.ItemByKey(self.no_list[2]).SetAttValue("DesLane", target_lane)
        except:
            pass

        self.Vissim.Simulation.RunSingleStep()
        self.set_veh_df()

        if hasattr(self, 'vehicle_error') and self.vehicle_error:
            self.termination_reason = "vehicle_error"
            return np.zeros(25), -100, True, {}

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

        reward, reward_info = self.calculate_reward(terminated, lc_success)

        # 종료 시 추가 정보 반환
        if terminated:
            reward_info['final_progress'] = self.get_accel_lane_progress()
            reward_info['min_ttc'] = self.episode_ttc_min
            reward_info['avg_speed_diff'] = np.mean(self.episode_speed_diffs) if self.episode_speed_diffs else 0

        return state, reward, terminated, reward_info

    def stop(self):
        self.Vissim.Simulation.Stop()


# ==================== SAC 네트워크 ====================
class SACActor(nn.Module):
    def __init__(self, state_dim, action_dim, hidden=256):
        super().__init__()
        self.fc1 = nn.Linear(state_dim, hidden)
        self.fc2 = nn.Linear(hidden, hidden)
        self.mean = nn.Linear(hidden, action_dim)
        self.log_std = nn.Linear(hidden, action_dim)

    def forward(self, x):
        x = F.relu(self.fc1(x))
        x = F.relu(self.fc2(x))
        return self.mean(x), torch.clamp(self.log_std(x), -20, 2)

    def sample(self, state):
        mean, log_std = self.forward(state)
        std = log_std.exp()
        normal = Normal(mean, std)
        x_t = normal.rsample()
        action = torch.tanh(x_t)
        log_prob = (normal.log_prob(x_t) - torch.log(1 - action.pow(2) + 1e-6)).sum(-1, keepdim=True)
        return action, log_prob, mean


class SACCritic(nn.Module):
    def __init__(self, state_dim, action_dim, hidden=256):
        super().__init__()
        self.fc1 = nn.Linear(state_dim + action_dim, hidden)
        self.fc2 = nn.Linear(hidden, hidden)
        self.fc3 = nn.Linear(hidden, 1)
        self.fc4 = nn.Linear(state_dim + action_dim, hidden)
        self.fc5 = nn.Linear(hidden, hidden)
        self.fc6 = nn.Linear(hidden, 1)

    def forward(self, state, action):
        x = torch.cat([state, action], -1)
        q1 = F.relu(self.fc1(x)); q1 = F.relu(self.fc2(q1)); q1 = self.fc3(q1)
        q2 = F.relu(self.fc4(x)); q2 = F.relu(self.fc5(q2)); q2 = self.fc6(q2)
        return q1, q2

    def q1_forward(self, state, action):
        x = torch.cat([state, action], -1)
        q1 = F.relu(self.fc1(x))
        q1 = F.relu(self.fc2(q1))
        return self.fc3(q1)


class SAC:
    def __init__(self, state_dim, action_dim, lr=3e-4, gamma=0.99, tau=0.005, alpha=0.2):
        self.gamma, self.tau = gamma, tau
        self.actor = SACActor(state_dim, action_dim).to(device)
        self.critic = SACCritic(state_dim, action_dim).to(device)
        self.critic_target = SACCritic(state_dim, action_dim).to(device)
        self.critic_target.load_state_dict(self.critic.state_dict())
        self.actor_opt = optim.Adam(self.actor.parameters(), lr=lr)
        self.critic_opt = optim.Adam(self.critic.parameters(), lr=lr)
        self.target_entropy = -action_dim
        self.log_alpha = torch.zeros(1, requires_grad=True, device=device)
        self.alpha_opt = optim.Adam([self.log_alpha], lr=lr)
        self.alpha = alpha

    def select_action(self, state, evaluate=False):
        state = torch.FloatTensor(state).unsqueeze(0).to(device)
        with torch.no_grad():
            if evaluate:
                mean, _ = self.actor(state)
                return torch.tanh(mean).cpu().numpy()[0]
            action, _, _ = self.actor.sample(state)
            return action.cpu().numpy()[0]

    def get_q_value(self, state, action):
        """Q-value 반환 (분석용)"""
        state = torch.FloatTensor(state).unsqueeze(0).to(device)
        action = torch.FloatTensor(action).unsqueeze(0).to(device)
        with torch.no_grad():
            q1, q2 = self.critic(state, action)
            return min(q1.item(), q2.item())

    def update(self, buffer, batch_size=256):
        states, actions, rewards, next_states, dones = buffer.sample(batch_size)
        with torch.no_grad():
            next_actions, next_log_probs, _ = self.actor.sample(next_states)
            q1_t, q2_t = self.critic_target(next_states, next_actions)
            target_q = rewards + (1 - dones) * self.gamma * (torch.min(q1_t, q2_t) - self.alpha * next_log_probs)

        q1, q2 = self.critic(states, actions)
        critic_loss = F.mse_loss(q1, target_q) + F.mse_loss(q2, target_q)
        self.critic_opt.zero_grad(); critic_loss.backward(); self.critic_opt.step()

        new_actions, log_probs, _ = self.actor.sample(states)
        q1_new, q2_new = self.critic(states, new_actions)
        actor_loss = (self.alpha * log_probs - torch.min(q1_new, q2_new)).mean()
        self.actor_opt.zero_grad(); actor_loss.backward(); self.actor_opt.step()

        alpha_loss = -(self.log_alpha * (log_probs + self.target_entropy).detach()).mean()
        self.alpha_opt.zero_grad(); alpha_loss.backward(); self.alpha_opt.step()
        self.alpha = min(self.log_alpha.exp().item(), 0.5)

        for p, tp in zip(self.critic.parameters(), self.critic_target.parameters()):
            tp.data.copy_(self.tau * p.data + (1 - self.tau) * tp.data)

        # 추가 통계 반환
        with torch.no_grad():
            mean_q = torch.min(q1, q2).mean().item()
            entropy = -log_probs.mean().item()

        return {
            'critic_loss': critic_loss.item(),
            'actor_loss': actor_loss.item(),
            'alpha': self.alpha,
            'mean_q': mean_q,
            'entropy': entropy
        }

    def save(self, path):
        torch.save({
            'actor': self.actor.state_dict(),
            'critic': self.critic.state_dict(),
            'critic_target': self.critic_target.state_dict(),
            'alpha': self.alpha,
            'log_alpha': self.log_alpha
        }, path)

    def load(self, path):
        ckpt = torch.load(path, map_location=device)
        self.actor.load_state_dict(ckpt['actor'])
        self.critic.load_state_dict(ckpt['critic'])
        self.critic_target.load_state_dict(ckpt['critic_target'])
        self.alpha = ckpt['alpha']


class ReplayBuffer:
    def __init__(self, capacity):
        self.buffer = deque(maxlen=capacity)

    def push(self, s, a, r, ns, d):
        self.buffer.append((s, a, r, ns, d))

    def sample(self, batch_size):
        batch = random.sample(self.buffer, batch_size)
        s, a, r, ns, d = zip(*batch)
        return (torch.FloatTensor(np.array(s)).to(device),
                torch.FloatTensor(np.array(a)).to(device),
                torch.FloatTensor(np.array(r)).unsqueeze(1).to(device),
                torch.FloatTensor(np.array(ns)).to(device),
                torch.FloatTensor(np.array(d)).unsqueeze(1).to(device))

    def __len__(self):
        return len(self.buffer)


# ==================== 상세 시각화 함수들 ====================
def plot_learning_curves(history, save_path):
    """기본 학습 곡선 (보상, 성공률, 에피소드 길이)"""
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 보상 곡선
    ax = axes[0, 0]
    ax.plot(history['rewards'], alpha=0.3, color='blue', label='Episode')
    if len(history['rewards']) >= 100:
        ma = pd.Series(history['rewards']).rolling(100).mean()
        ax.plot(ma, 'r-', linewidth=2, label='MA(100)')
    ax.set_xlabel('Episode')
    ax.set_ylabel('Reward')
    ax.set_title('학습 곡선 (보상)')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # 성공률
    ax = axes[0, 1]
    success = [1 if r == 'LC_complete' else 0 for r in history['results']]
    sr_50 = pd.Series(success).rolling(50).mean() * 100
    sr_100 = pd.Series(success).rolling(100).mean() * 100
    ax.plot(sr_50, 'b-', alpha=0.5, label='MA(50)')
    ax.plot(sr_100, 'r-', linewidth=2, label='MA(100)')
    ax.set_xlabel('Episode')
    ax.set_ylabel('Success Rate (%)')
    ax.set_title('성공률')
    ax.legend()
    ax.grid(True, alpha=0.3)
    ax.set_ylim(0, 105)

    # 에피소드 길이
    ax = axes[1, 0]
    ax.plot(history['steps'], alpha=0.3, color='green')
    if len(history['steps']) >= 100:
        ma = pd.Series(history['steps']).rolling(100).mean()
        ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Steps')
    ax.set_title('에피소드 길이')
    ax.grid(True, alpha=0.3)

    # 종료 원인 분포
    ax = axes[1, 1]
    counts = Counter(history['results'])
    colors = ['green' if k == 'LC_complete' else 'red' for k in counts.keys()]
    bars = ax.bar(counts.keys(), counts.values(), color=colors)
    ax.set_xlabel('Termination Reason')
    ax.set_ylabel('Count')
    ax.set_title('종료 원인 분포')
    plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')

    # 막대 위에 수치 표시
    for bar, count in zip(bars, counts.values()):
        ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 10,
                str(count), ha='center', va='bottom', fontsize=9)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'learning_curves.png'), dpi=150)
    plt.close()


def plot_loss_curves(history, save_path):
    """손실 함수 곡선 (Actor, Critic, Alpha)"""
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # Critic Loss
    ax = axes[0, 0]
    if history['critic_loss']:
        ax.plot(history['critic_loss'], alpha=0.3, color='blue')
        if len(history['critic_loss']) >= 100:
            ma = pd.Series(history['critic_loss']).rolling(100).mean()
            ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Update Step')
    ax.set_ylabel('Loss')
    ax.set_title('Critic Loss')
    ax.grid(True, alpha=0.3)

    # Actor Loss
    ax = axes[0, 1]
    if history['actor_loss']:
        ax.plot(history['actor_loss'], alpha=0.3, color='green')
        if len(history['actor_loss']) >= 100:
            ma = pd.Series(history['actor_loss']).rolling(100).mean()
            ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Update Step')
    ax.set_ylabel('Loss')
    ax.set_title('Actor Loss')
    ax.grid(True, alpha=0.3)

    # Alpha (Temperature)
    ax = axes[1, 0]
    if history['alpha']:
        ax.plot(history['alpha'], color='purple', linewidth=1)
    ax.set_xlabel('Update Step')
    ax.set_ylabel('Alpha')
    ax.set_title('Temperature (Alpha)')
    ax.axhline(y=0.5, color='r', linestyle='--', label='Upper Limit')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # Mean Q-Value
    ax = axes[1, 1]
    if history['mean_q']:
        ax.plot(history['mean_q'], alpha=0.3, color='orange')
        if len(history['mean_q']) >= 100:
            ma = pd.Series(history['mean_q']).rolling(100).mean()
            ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Update Step')
    ax.set_ylabel('Mean Q-Value')
    ax.set_title('Mean Q-Value')
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'loss_curves.png'), dpi=150)
    plt.close()


def plot_safety_analysis(history, save_path):
    """안전성 분석 (TTC, 충돌률)"""
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 최소 TTC 분포
    ax = axes[0, 0]
    min_ttcs = [t for t in history['min_ttc'] if t < 10]  # 무한대 제외
    if min_ttcs:
        ax.hist(min_ttcs, bins=50, color='blue', alpha=0.7, edgecolor='black')
        ax.axvline(x=0.5, color='r', linestyle='--', linewidth=2, label='Critical (0.5s)')
        ax.axvline(x=1.0, color='orange', linestyle='--', linewidth=2, label='Warning (1.0s)')
        ax.axvline(x=1.5, color='yellow', linestyle='--', linewidth=2, label='Caution (1.5s)')
    ax.set_xlabel('Minimum TTC (s)')
    ax.set_ylabel('Count')
    ax.set_title('최소 TTC 분포')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # TTC 추세
    ax = axes[0, 1]
    valid_ttc = [min(t, 5) for t in history['min_ttc']]  # 5초 이상은 5로 클리핑
    if valid_ttc:
        ax.plot(valid_ttc, alpha=0.3, color='blue')
        if len(valid_ttc) >= 100:
            ma = pd.Series(valid_ttc).rolling(100).mean()
            ax.plot(ma, 'r-', linewidth=2)
        ax.axhline(y=0.5, color='r', linestyle='--', alpha=0.5)
        ax.axhline(y=1.0, color='orange', linestyle='--', alpha=0.5)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Min TTC (s)')
    ax.set_title('최소 TTC 추세')
    ax.grid(True, alpha=0.3)

    # 충돌률 추세
    ax = axes[1, 0]
    crash = [1 if r == 'crash' else 0 for r in history['results']]
    if crash:
        crash_rate = pd.Series(crash).rolling(100).mean() * 100
        ax.plot(crash_rate, color='red', linewidth=2)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Crash Rate (%)')
    ax.set_title('충돌률 (MA100)')
    ax.grid(True, alpha=0.3)
    ax.set_ylim(0, max(50, crash_rate.max() * 1.1) if len(crash) > 100 else 50)

    # 위험 상황 발생 비율
    ax = axes[1, 1]
    ttc_critical = sum(1 for t in history['min_ttc'] if t < 0.5)
    ttc_warning = sum(1 for t in history['min_ttc'] if 0.5 <= t < 1.0)
    ttc_caution = sum(1 for t in history['min_ttc'] if 1.0 <= t < 1.5)
    ttc_safe = sum(1 for t in history['min_ttc'] if t >= 1.5)

    categories = ['Critical\n(<0.5s)', 'Warning\n(0.5-1.0s)', 'Caution\n(1.0-1.5s)', 'Safe\n(>1.5s)']
    values = [ttc_critical, ttc_warning, ttc_caution, ttc_safe]
    colors = ['red', 'orange', 'yellow', 'green']
    ax.bar(categories, values, color=colors, edgecolor='black')
    ax.set_ylabel('Count')
    ax.set_title('TTC 범주별 에피소드 수')

    for i, v in enumerate(values):
        ax.text(i, v + 10, str(v), ha='center', fontsize=10)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'safety_analysis.png'), dpi=150)
    plt.close()


def plot_efficiency_analysis(history, save_path):
    """효율성 분석 (합류 위치, 속도 매칭)"""
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 합류 위치 분포 (성공 에피소드만)
    ax = axes[0, 0]
    success_progress = [p for p, r in zip(history['final_progress'], history['results']) if r == 'LC_complete']
    if success_progress:
        ax.hist(success_progress, bins=30, color='green', alpha=0.7, edgecolor='black')
        ax.axvline(x=0.6, color='blue', linestyle='--', linewidth=2, label='Early (60%)')
        ax.axvline(x=0.8, color='orange', linestyle='--', linewidth=2, label='Optimal (80%)')
        ax.axvline(x=0.9, color='red', linestyle='--', linewidth=2, label='Late (90%)')
        mean_prog = np.mean(success_progress)
        ax.axvline(x=mean_prog, color='black', linestyle='-', linewidth=2, label=f'Mean: {mean_prog:.2f}')
    ax.set_xlabel('Merge Position (% of accel lane)')
    ax.set_ylabel('Count')
    ax.set_title('합류 위치 분포 (성공 에피소드)')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # 합류 위치 추세
    ax = axes[0, 1]
    success_idx = [i for i, r in enumerate(history['results']) if r == 'LC_complete']
    if success_idx and success_progress:
        ax.scatter(success_idx, success_progress, alpha=0.3, s=10, color='green')
        if len(success_progress) >= 50:
            # 이동 평균
            df = pd.DataFrame({'idx': success_idx, 'prog': success_progress})
            ma = df['prog'].rolling(50).mean()
            ax.plot(success_idx, ma, 'r-', linewidth=2)
    ax.axhline(y=0.8, color='orange', linestyle='--', alpha=0.5)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Merge Position')
    ax.set_title('합류 위치 추세')
    ax.grid(True, alpha=0.3)

    # 속도 차이 분포 (성공 에피소드)
    ax = axes[1, 0]
    success_speed_diff = [s for s, r in zip(history['avg_speed_diff'], history['results']) if r == 'LC_complete']
    if success_speed_diff:
        ax.hist(success_speed_diff, bins=30, color='blue', alpha=0.7, edgecolor='black')
        ax.axvline(x=5, color='green', linestyle='--', linewidth=2, label='Perfect (<5 km/h)')
        ax.axvline(x=10, color='orange', linestyle='--', linewidth=2, label='Good (<10 km/h)')
        mean_spd = np.mean(success_speed_diff)
        ax.axvline(x=mean_spd, color='black', linestyle='-', linewidth=2, label=f'Mean: {mean_spd:.1f}')
    ax.set_xlabel('Avg Speed Difference (km/h)')
    ax.set_ylabel('Count')
    ax.set_title('평균 속도 차이 분포 (성공 에피소드)')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # 에피소드 길이 vs 성공 여부
    ax = axes[1, 1]
    success_steps = [s for s, r in zip(history['steps'], history['results']) if r == 'LC_complete']
    fail_steps = [s for s, r in zip(history['steps'], history['results']) if r != 'LC_complete']

    data = []
    labels = []
    if success_steps:
        data.append(success_steps)
        labels.append(f'Success\n(n={len(success_steps)})')
    if fail_steps:
        data.append(fail_steps)
        labels.append(f'Fail\n(n={len(fail_steps)})')

    if data:
        bp = ax.boxplot(data, labels=labels, patch_artist=True)
        colors = ['green', 'red'][:len(data)]
        for patch, color in zip(bp['boxes'], colors):
            patch.set_facecolor(color)
            patch.set_alpha(0.5)
    ax.set_ylabel('Steps')
    ax.set_title('에피소드 길이 비교')
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'efficiency_analysis.png'), dpi=150)
    plt.close()


def plot_action_analysis(history, save_path):
    """행동 분석"""
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 행동 분포 (최근 500 에피소드)
    recent_actions = history['all_actions'][-500:] if len(history['all_actions']) > 500 else history['all_actions']
    if recent_actions:
        all_actions = np.vstack(recent_actions) if recent_actions else np.array([])

        if len(all_actions) > 0:
            # Ego 가속도 분포
            ax = axes[0, 0]
            ax.hist(all_actions[:, 0], bins=50, color='blue', alpha=0.7, edgecolor='black')
            ax.set_xlabel('Ego Acceleration (normalized)')
            ax.set_ylabel('Count')
            ax.set_title('자차 가속도 분포')
            ax.grid(True, alpha=0.3)

            # 주변차 제어 분포
            ax = axes[0, 1]
            ax.hist(all_actions[:, 1], bins=50, alpha=0.5, label='Veh0 Acc', color='green')
            ax.hist(all_actions[:, 2], bins=50, alpha=0.5, label='Veh1 Acc', color='orange')
            ax.set_xlabel('Acceleration (normalized)')
            ax.set_ylabel('Count')
            ax.set_title('주변차 가속도 분포')
            ax.legend()
            ax.grid(True, alpha=0.3)

            # 차로변경 결정 분포
            ax = axes[1, 0]
            lc_decisions = all_actions[:, 3]
            ax.hist(lc_decisions, bins=50, color='purple', alpha=0.7, edgecolor='black')
            ax.axvline(x=0.5, color='red', linestyle='--', linewidth=2, label='Threshold')
            ax.set_xlabel('Lane Change Decision')
            ax.set_ylabel('Count')
            ax.set_title('차로변경 결정 분포')
            ax.legend()
            ax.grid(True, alpha=0.3)

            # 차로변경 결정 비율 추세
            ax = axes[1, 1]
            lc_ratio_per_ep = []
            for actions in history['all_actions']:
                if len(actions) > 0:
                    ratio = np.mean(actions[:, 3] > 0.5)
                    lc_ratio_per_ep.append(ratio)
            if lc_ratio_per_ep:
                ax.plot(lc_ratio_per_ep, alpha=0.3, color='purple')
                if len(lc_ratio_per_ep) >= 100:
                    ma = pd.Series(lc_ratio_per_ep).rolling(100).mean()
                    ax.plot(ma, 'r-', linewidth=2)
            ax.set_xlabel('Episode')
            ax.set_ylabel('LC Decision Ratio')
            ax.set_title('차로변경 결정 비율 추세')
            ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'action_analysis.png'), dpi=150)
    plt.close()


def plot_phase_analysis(history, save_path):
    """학습 단계별 분석"""
    n_episodes = len(history['rewards'])
    phases = [
        ('초기 (1-500)', 0, min(500, n_episodes)),
        ('중기 (501-1500)', min(500, n_episodes), min(1500, n_episodes)),
        ('후기 (1501-3000)', min(1500, n_episodes), n_episodes)
    ]

    fig, axes = plt.subplots(2, 3, figsize=(18, 10))

    for idx, (name, start, end) in enumerate(phases):
        if start >= end:
            continue

        # 성공률
        ax = axes[0, idx]
        results = history['results'][start:end]
        counts = Counter(results)
        total = len(results)
        success_rate = counts.get('LC_complete', 0) / total * 100 if total > 0 else 0

        labels = list(counts.keys())
        sizes = list(counts.values())
        colors = ['green' if l == 'LC_complete' else 'red' for l in labels]

        ax.pie(sizes, labels=labels, colors=colors, autopct='%1.1f%%', startangle=90)
        ax.set_title(f'{name}\n성공률: {success_rate:.1f}%')

        # 보상 분포
        ax = axes[1, idx]
        rewards = history['rewards'][start:end]
        ax.hist(rewards, bins=30, color='blue', alpha=0.7, edgecolor='black')
        ax.axvline(x=np.mean(rewards), color='red', linestyle='--', linewidth=2,
                   label=f'Mean: {np.mean(rewards):.1f}')
        ax.set_xlabel('Reward')
        ax.set_ylabel('Count')
        ax.set_title(f'{name}\n보상 분포')
        ax.legend()
        ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'phase_analysis.png'), dpi=150)
    plt.close()


def plot_entropy_analysis(history, save_path):
    """엔트로피 및 탐색/활용 분석"""
    fig, axes = plt.subplots(1, 2, figsize=(14, 5))

    # 엔트로피 추세
    ax = axes[0]
    if history['entropy']:
        ax.plot(history['entropy'], alpha=0.3, color='blue')
        if len(history['entropy']) >= 100:
            ma = pd.Series(history['entropy']).rolling(100).mean()
            ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Update Step')
    ax.set_ylabel('Entropy')
    ax.set_title('Policy Entropy')
    ax.grid(True, alpha=0.3)

    # Alpha vs 성공률 관계
    ax = axes[1]
    if history['alpha'] and len(history['alpha']) > 100:
        # 에피소드당 평균 alpha 계산 (대략적)
        updates_per_ep = len(history['alpha']) // len(history['rewards'])
        if updates_per_ep > 0:
            alpha_per_ep = []
            for i in range(len(history['rewards'])):
                start = i * updates_per_ep
                end = min((i + 1) * updates_per_ep, len(history['alpha']))
                if start < end:
                    alpha_per_ep.append(np.mean(history['alpha'][start:end]))

            success = [1 if r == 'LC_complete' else 0 for r in history['results']]

            # 둘 다 같은 길이로 맞추기
            min_len = min(len(alpha_per_ep), len(success))
            alpha_per_ep = alpha_per_ep[:min_len]
            success = success[:min_len]

            ax.scatter(alpha_per_ep, success, alpha=0.1, s=10)

            # 빈(bin)별 평균
            alpha_bins = np.linspace(min(alpha_per_ep), max(alpha_per_ep), 20)
            bin_centers = []
            bin_success = []
            for i in range(len(alpha_bins) - 1):
                mask = (np.array(alpha_per_ep) >= alpha_bins[i]) & (np.array(alpha_per_ep) < alpha_bins[i+1])
                if sum(mask) > 0:
                    bin_centers.append((alpha_bins[i] + alpha_bins[i+1]) / 2)
                    bin_success.append(np.mean(np.array(success)[mask]))

            ax.plot(bin_centers, bin_success, 'r-', linewidth=2, marker='o')

    ax.set_xlabel('Alpha')
    ax.set_ylabel('Success Rate')
    ax.set_title('Alpha vs Success Rate')
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'entropy_analysis.png'), dpi=150)
    plt.close()


def save_detailed_report(history, save_path, training_time):
    """상세 학습 리포트 저장"""
    report = []
    report.append("=" * 70)
    report.append("SAC 상세 학습 리포트")
    report.append("=" * 70)
    report.append(f"\n생성 시간: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    report.append(f"학습 시간: {training_time:.1f}분")
    report.append(f"총 에피소드: {len(history['rewards'])}")

    # 전체 통계
    report.append("\n" + "=" * 70)
    report.append("1. 전체 성능 요약")
    report.append("=" * 70)

    success_count = sum(1 for r in history['results'] if r == 'LC_complete')
    crash_count = sum(1 for r in history['results'] if r == 'crash')
    total = len(history['results'])

    report.append(f"\n성공률: {success_count}/{total} ({success_count/total*100:.2f}%)")
    report.append(f"충돌률: {crash_count}/{total} ({crash_count/total*100:.2f}%)")
    report.append(f"평균 보상: {np.mean(history['rewards']):.2f}")
    report.append(f"최고 보상: {max(history['rewards']):.2f}")
    report.append(f"평균 에피소드 길이: {np.mean(history['steps']):.2f}")

    # 단계별 분석
    report.append("\n" + "=" * 70)
    report.append("2. 학습 단계별 분석")
    report.append("=" * 70)

    phases = [
        ('초기 (1-500)', 0, min(500, total)),
        ('중기 (501-1500)', min(500, total), min(1500, total)),
        ('후기 (1501-3000)', min(1500, total), total)
    ]

    for name, start, end in phases:
        if start >= end:
            continue
        results = history['results'][start:end]
        rewards = history['rewards'][start:end]
        sr = sum(1 for r in results if r == 'LC_complete') / len(results) * 100
        cr = sum(1 for r in results if r == 'crash') / len(results) * 100
        report.append(f"\n[{name}]")
        report.append(f"  에피소드 수: {end - start}")
        report.append(f"  성공률: {sr:.2f}%")
        report.append(f"  충돌률: {cr:.2f}%")
        report.append(f"  평균 보상: {np.mean(rewards):.2f}")

    # 최종 100 에피소드
    report.append("\n" + "=" * 70)
    report.append("3. 최종 100 에피소드 분석")
    report.append("=" * 70)

    final_results = history['results'][-100:]
    final_rewards = history['rewards'][-100:]
    final_steps = history['steps'][-100:]
    final_ttc = history['min_ttc'][-100:]
    final_progress = [p for p, r in zip(history['final_progress'][-100:], final_results) if r == 'LC_complete']

    final_sr = sum(1 for r in final_results if r == 'LC_complete') / 100 * 100
    final_cr = sum(1 for r in final_results if r == 'crash') / 100 * 100

    report.append(f"\n성공률: {final_sr:.1f}%")
    report.append(f"충돌률: {final_cr:.1f}%")
    report.append(f"평균 보상: {np.mean(final_rewards):.2f}")
    report.append(f"평균 에피소드 길이: {np.mean(final_steps):.2f}")
    report.append(f"평균 최소 TTC: {np.mean([t for t in final_ttc if t < 10]):.2f}초")
    if final_progress:
        report.append(f"평균 합류 위치: {np.mean(final_progress)*100:.1f}%")

    # 안전성 분석
    report.append("\n" + "=" * 70)
    report.append("4. 안전성 분석")
    report.append("=" * 70)

    ttc_critical = sum(1 for t in history['min_ttc'] if t < 0.5)
    ttc_warning = sum(1 for t in history['min_ttc'] if 0.5 <= t < 1.0)
    ttc_caution = sum(1 for t in history['min_ttc'] if 1.0 <= t < 1.5)
    ttc_safe = sum(1 for t in history['min_ttc'] if t >= 1.5)

    report.append(f"\nTTC < 0.5초 (위험): {ttc_critical}회 ({ttc_critical/total*100:.2f}%)")
    report.append(f"TTC 0.5-1.0초 (경고): {ttc_warning}회 ({ttc_warning/total*100:.2f}%)")
    report.append(f"TTC 1.0-1.5초 (주의): {ttc_caution}회 ({ttc_caution/total*100:.2f}%)")
    report.append(f"TTC > 1.5초 (안전): {ttc_safe}회 ({ttc_safe/total*100:.2f}%)")

    # 종료 원인 분포
    report.append("\n" + "=" * 70)
    report.append("5. 종료 원인 분석")
    report.append("=" * 70)

    counts = Counter(history['results'])
    for reason, count in sorted(counts.items(), key=lambda x: -x[1]):
        report.append(f"\n{reason}: {count}회 ({count/total*100:.2f}%)")

    # 하이퍼파라미터
    report.append("\n" + "=" * 70)
    report.append("6. 하이퍼파라미터")
    report.append("=" * 70)
    report.append(f"\nAlgorithm: SAC (Soft Actor-Critic)")
    report.append(f"Learning Rate: 3e-4")
    report.append(f"Gamma: 0.99")
    report.append(f"Tau: 0.005")
    report.append(f"Alpha Upper Limit: 0.5")
    report.append(f"Batch Size: 256")
    report.append(f"Replay Buffer: 100,000")
    report.append(f"Hidden Layers: 256-256")

    report.append("\n" + "=" * 70)

    # 파일 저장
    report_text = "\n".join(report)
    with open(os.path.join(save_path, 'training_report.txt'), 'w', encoding='utf-8') as f:
        f.write(report_text)

    print("\n" + report_text)


# ==================== 학습 함수 ====================
def train_sac(num_episodes=3000):
    network_path = r'D:\D바탕화면\2025.09_석사4기 수업\강화학습\개인연구\RL'
    save_base = r'D:\D바탕화면\2025.09_석사4기 수업\강화학습\개인연구\RL\new project'

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    save_path = os.path.join(save_base, f'sac_detailed_{timestamp}')
    os.makedirs(save_path, exist_ok=True)

    att = ('Simsec', 'No', 'Speed', "DesSpeed", "Pos", "OrientationAngle", "length",
           'Spacing', "Acceleration", "Lane\\Link", "Lane", 'DistTravTot',
           "TmInNetTot", "VehType", "done", "DesLane")

    print("=" * 70)
    print(f"SAC 상세 학습 시작")
    print(f"에피소드: {num_episodes}")
    print(f"결과 저장 경로: {save_path}")
    print("=" * 70)

    # VISSIM 로드
    Vissim = load_network(network_path, 'LC_test.inpx', 'LC_test.layx')
    env = VissimEnv(Vissim, 1, 100, 640, att, [27, 55], 999)
    env.stop()

    # SAC 에이전트 및 버퍼
    agent = SAC(25, 4)
    buffer = ReplayBuffer(100000)

    # 기록용 딕셔너리
    history = {
        'rewards': [],
        'steps': [],
        'results': [],
        'min_ttc': [],
        'final_progress': [],
        'avg_speed_diff': [],
        'critic_loss': [],
        'actor_loss': [],
        'alpha': [],
        'mean_q': [],
        'entropy': [],
        'all_actions': []
    }

    best_reward = -float('inf')
    best_success_rate = 0
    start_time = datetime.now()

    # CSV 로그 파일
    csv_path = os.path.join(save_path, 'training_log.csv')
    with open(csv_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow(['episode', 'reward', 'steps', 'result', 'min_ttc',
                        'final_progress', 'avg_speed_diff', 'success_rate_100'])

    for ep in range(1, num_episodes + 1):
        state = env.reset()
        ep_reward, ep_steps = 0, 0
        done = False
        ep_actions = []

        while not done:
            if len(buffer) < 1000:
                action = np.random.uniform(-1, 1, 4)
            else:
                action = agent.select_action(state)

            ep_actions.append(action.copy())
            next_state, reward, done, info = env.step(action)
            buffer.push(state, action, reward, next_state, float(done))
            state = next_state
            ep_reward += reward
            ep_steps += 1

            if len(buffer) > 256:
                update_info = agent.update(buffer)
                history['critic_loss'].append(update_info['critic_loss'])
                history['actor_loss'].append(update_info['actor_loss'])
                history['alpha'].append(update_info['alpha'])
                history['mean_q'].append(update_info['mean_q'])
                history['entropy'].append(update_info['entropy'])

        # 에피소드 기록
        history['rewards'].append(ep_reward)
        history['steps'].append(ep_steps)
        history['results'].append(env.termination_reason)
        history['min_ttc'].append(info.get('min_ttc', float('inf')))
        history['final_progress'].append(info.get('final_progress', 0))
        history['avg_speed_diff'].append(info.get('avg_speed_diff', 0))
        history['all_actions'].append(np.array(ep_actions))

        # 최고 보상 모델 저장
        if ep_reward > best_reward:
            best_reward = ep_reward
            agent.save(os.path.join(save_path, 'sac_best_reward.pt'))

        # 최고 성공률 모델 저장 (100 에피소드 이후)
        if ep >= 100:
            recent_sr = sum(1 for r in history['results'][-100:] if r == 'LC_complete')
            if recent_sr > best_success_rate:
                best_success_rate = recent_sr
                agent.save(os.path.join(save_path, 'sac_best_success.pt'))

        # CSV 로그 기록
        with open(csv_path, 'a', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            sr_100 = sum(1 for r in history['results'][-100:] if r == 'LC_complete') if ep >= 100 else 0
            writer.writerow([ep, ep_reward, ep_steps, env.termination_reason,
                           info.get('min_ttc', 'inf'), info.get('final_progress', 0),
                           info.get('avg_speed_diff', 0), sr_100])

        # 진행 상황 출력
        if ep % 50 == 0:
            avg = np.mean(history['rewards'][-50:])
            sr = sum(1 for r in history['results'][-50:] if r == 'LC_complete') / 50 * 100
            elapsed = (datetime.now() - start_time).total_seconds() / 60
            eta = elapsed / ep * (num_episodes - ep)
            print(f"Ep {ep}/{num_episodes} | Avg: {avg:.1f} | SR: {sr:.1f}% | "
                  f"Alpha: {history['alpha'][-1] if history['alpha'] else 0:.3f} | "
                  f"Time: {elapsed:.1f}m | ETA: {eta:.1f}m")

        # 체크포인트 저장 (500 에피소드마다)
        if ep % 500 == 0:
            agent.save(os.path.join(save_path, f'sac_checkpoint_{ep}.pt'))

            # 중간 시각화 저장
            plot_learning_curves(history, save_path)
            plot_loss_curves(history, save_path)

    # 최종 모델 저장
    agent.save(os.path.join(save_path, 'sac_final.pt'))

    # 학습 시간
    training_time = (datetime.now() - start_time).total_seconds() / 60

    # 모든 시각화 저장
    print("\n시각화 생성 중...")
    plot_learning_curves(history, save_path)
    plot_loss_curves(history, save_path)
    plot_safety_analysis(history, save_path)
    plot_efficiency_analysis(history, save_path)
    plot_action_analysis(history, save_path)
    plot_phase_analysis(history, save_path)
    plot_entropy_analysis(history, save_path)

    # 상세 리포트 저장
    save_detailed_report(history, save_path, training_time)

    # 전체 데이터 저장
    with open(os.path.join(save_path, 'training_history.pkl'), 'wb') as f:
        # all_actions는 너무 크므로 최근 500개만 저장
        history_save = history.copy()
        history_save['all_actions'] = history['all_actions'][-500:]
        pickle.dump(history_save, f)

    env.stop()

    print("\n" + "=" * 70)
    print("학습 완료!")
    print("=" * 70)
    print(f"\n저장 위치: {save_path}")
    print(f"학습 시간: {training_time:.1f}분")
    print(f"최종 성공률: {best_success_rate}%")

    return agent, history


if __name__ == "__main__":
    agent, history = train_sac(num_episodes=3000)
