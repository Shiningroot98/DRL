# -*- coding: utf-8 -*-
"""
PPO만 학습하고 기존 SAC 결과와 비교
"""

import win32com.client as com
import os
import random
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import pickle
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
        self.accel_lane_end = 800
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
        ego_speed, ego_pos = self.spd_list[2], self.pos_list[2]
        progress = self.get_accel_lane_progress()
        mainline_speed = self.get_mainline_avg_speed()
        min_ttc = self.get_min_ttc()

        if terminated:
            if lc_success:
                reward += 100 + 50 * (1 - self.n_step / self.max_steps)
                if progress <= 0.6: reward += 20
                elif progress <= 0.8: reward += 30
                elif progress <= 0.9: reward += 10
                else: reward -= 30
                speed_diff = abs(ego_speed - mainline_speed) * 3.6
                if speed_diff < 5: reward += 20
                elif speed_diff < 10: reward += 10
            elif self.termination_reason == 'crash': reward -= 200
            elif self.termination_reason == 'merge_fail': reward -= 200
            elif self.termination_reason in ['limit_spd', 'timeout']: reward -= 100

        if min_ttc < self.ttc_critical: reward -= 10
        elif min_ttc < self.ttc_warning: reward -= 2 * (self.ttc_warning - min_ttc)
        elif min_ttc < self.ttc_caution: reward -= 0.5 * (self.ttc_caution - min_ttc)
        elif min_ttc > self.ttc_safe: reward += 1.0

        if not terminated:
            progress_dist = ego_pos - self.prev_ego_pos
            if progress_dist > 0: reward += 0.5 * progress_dist
            speed_diff = abs(ego_speed - mainline_speed) * 3.6
            if speed_diff > 20: reward -= 0.2 * (speed_diff - 20)
            if ego_speed < self.low_speed_threshold:
                self.low_speed_duration += 1
                if self.low_speed_duration >= self.low_speed_time_limit: reward -= 1
            else: self.low_speed_duration = 0

        self.prev_ego_pos = ego_pos
        return reward

    def step(self, action, target_lane=2):
        self.n_step += 1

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

        reward = self.calculate_reward(terminated, lc_success)
        return state, reward, terminated, {}

    def stop(self):
        self.Vissim.Simulation.Stop()


# ==================== PPO 구현 ====================
class PPOActorCritic(nn.Module):
    def __init__(self, state_dim, action_dim, hidden=256):
        super().__init__()
        self.shared = nn.Sequential(nn.Linear(state_dim, hidden), nn.ReLU(),
                                    nn.Linear(hidden, hidden), nn.ReLU())
        self.actor_mean = nn.Linear(hidden, action_dim)
        self.actor_log_std = nn.Parameter(torch.zeros(1, action_dim))
        self.critic = nn.Linear(hidden, 1)

    def forward(self, x):
        shared = self.shared(x)
        return self.actor_mean(shared), self.actor_log_std.exp(), self.critic(shared)

    def get_action(self, state, det=False):
        mean, std, value = self.forward(state)
        if det:
            return torch.tanh(mean), None, value
        dist = Normal(mean, std)
        raw = dist.rsample()
        action = torch.tanh(raw)
        log_prob = (dist.log_prob(raw) - torch.log(1 - action.pow(2) + 1e-6)).sum(-1, keepdim=True)
        return action, log_prob, value


class PPO:
    def __init__(self, state_dim, action_dim, lr=3e-4, gamma=0.99, gae_lambda=0.95, clip=0.2):
        self.gamma, self.gae_lambda, self.clip = gamma, gae_lambda, clip
        self.policy = PPOActorCritic(state_dim, action_dim).to(device)
        self.optimizer = optim.Adam(self.policy.parameters(), lr=lr)
        self.buffer = {'s': [], 'a': [], 'r': [], 'v': [], 'lp': [], 'd': []}

    def select_action(self, state, evaluate=False):
        state = torch.FloatTensor(state).unsqueeze(0).to(device)
        with torch.no_grad():
            action, log_prob, value = self.policy.get_action(state, det=evaluate)
        return action.cpu().numpy()[0], log_prob.cpu().numpy()[0] if log_prob is not None else 0, value.item()

    def store(self, s, a, r, v, lp, d):
        self.buffer['s'].append(s); self.buffer['a'].append(a); self.buffer['r'].append(r)
        self.buffer['v'].append(v); self.buffer['lp'].append(lp); self.buffer['d'].append(d)

    def update(self, last_value, n_epochs=10, batch_size=64):
        rewards = np.array(self.buffer['r'])
        values = np.array(self.buffer['v'] + [last_value])
        dones = np.array(self.buffer['d'] + [False])

        advantages = np.zeros_like(rewards)
        last_gae = 0
        for t in reversed(range(len(rewards))):
            delta = rewards[t] + self.gamma * values[t+1] * (1 - dones[t+1]) - values[t]
            advantages[t] = last_gae = delta + self.gamma * self.gae_lambda * (1 - dones[t+1]) * last_gae
        returns = advantages + values[:-1]
        advantages = (advantages - advantages.mean()) / (advantages.std() + 1e-8)

        states = torch.FloatTensor(np.array(self.buffer['s'])).to(device)
        actions = torch.FloatTensor(np.array(self.buffer['a'])).to(device)
        old_log_probs = torch.FloatTensor(np.array(self.buffer['lp'])).to(device)
        returns_t = torch.FloatTensor(returns).unsqueeze(1).to(device)
        advantages_t = torch.FloatTensor(advantages).unsqueeze(1).to(device)

        total_loss = 0
        n = len(self.buffer['s'])
        for _ in range(n_epochs):
            indices = np.random.permutation(n)
            for start in range(0, n, batch_size):
                idx = indices[start:start+batch_size]
                mean, std, vals = self.policy.forward(states[idx])
                dist = Normal(mean, std)
                raw = torch.atanh(torch.clamp(actions[idx], -0.999, 0.999))
                log_probs = (dist.log_prob(raw) - torch.log(1 - actions[idx].pow(2) + 1e-6)).sum(-1, keepdim=True)

                ratio = torch.exp(log_probs - old_log_probs[idx])
                surr1 = ratio * advantages_t[idx]
                surr2 = torch.clamp(ratio, 1-self.clip, 1+self.clip) * advantages_t[idx]
                policy_loss = -torch.min(surr1, surr2).mean()
                value_loss = F.mse_loss(vals, returns_t[idx])
                loss = policy_loss + 0.5 * value_loss

                self.optimizer.zero_grad()
                loss.backward()
                nn.utils.clip_grad_norm_(self.policy.parameters(), 0.5)
                self.optimizer.step()
                total_loss += loss.item()

        self.buffer = {'s': [], 'a': [], 'r': [], 'v': [], 'lp': [], 'd': []}
        return total_loss / (n_epochs * max(1, n // batch_size))

    def save(self, path):
        torch.save({'policy': self.policy.state_dict()}, path)

    def load(self, path):
        self.policy.load_state_dict(torch.load(path, map_location=device)['policy'])


# ==================== 학습 함수 ====================
def train_ppo(env, num_episodes=1500, save_path='.'):
    agent = PPO(25, 4)
    results = {'rewards': [], 'steps': [], 'results': [], 'losses': []}
    best_reward = -float('inf')
    rollout_steps = 256

    print("\n" + "="*60)
    print("PPO 학습 시작")
    print("="*60)

    state = env.reset()
    ep_reward, ep_steps, current_ep = 0, 0, 1

    while current_ep <= num_episodes:
        for _ in range(rollout_steps):
            action, log_prob, value = agent.select_action(state)
            next_state, reward, done, _ = env.step(action)
            agent.store(state, action, reward, value, log_prob, done)
            state = next_state
            ep_reward += reward
            ep_steps += 1

            if done:
                results['rewards'].append(ep_reward)
                results['steps'].append(ep_steps)
                results['results'].append(env.termination_reason)

                if ep_reward > best_reward:
                    best_reward = ep_reward
                    agent.save(os.path.join(save_path, 'ppo_best.pt'))

                if current_ep % 50 == 0:
                    avg = np.mean(results['rewards'][-50:])
                    sr = sum(1 for r in results['results'][-50:] if r == 'LC_complete') / 50 * 100
                    print(f"PPO Ep {current_ep}/{num_episodes} | Avg: {avg:.1f} | SR: {sr:.1f}%")

                current_ep += 1
                state = env.reset()
                ep_reward, ep_steps = 0, 0

                if current_ep > num_episodes:
                    break

        if len(agent.buffer['s']) > 0:
            _, _, last_v = agent.select_action(state)
            loss = agent.update(last_v)
            results['losses'].append(loss)

    agent.save(os.path.join(save_path, 'ppo_final.pt'))
    return agent, results


# ==================== 시각화 함수 ====================
def plot_individual_results(results, name, save_path):
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 보상 곡선
    ax = axes[0, 0]
    ax.plot(results['rewards'], alpha=0.4, label='Episode')
    if len(results['rewards']) >= 50:
        ma = pd.Series(results['rewards']).rolling(50).mean()
        ax.plot(ma, 'r-', linewidth=2, label='MA(50)')
    ax.set_xlabel('Episode')
    ax.set_ylabel('Reward')
    ax.set_title(f'{name} - 학습 곡선')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # 성공률
    ax = axes[0, 1]
    window = 50
    success = [1 if r == 'LC_complete' else 0 for r in results['results']]
    sr = pd.Series(success).rolling(window).mean() * 100
    ax.plot(sr)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Success Rate (%)')
    ax.set_title(f'{name} - 성공률 (MA{window})')
    ax.grid(True, alpha=0.3)
    ax.set_ylim(0, 105)

    # 에피소드 길이
    ax = axes[1, 0]
    ax.plot(results['steps'], alpha=0.5)
    if len(results['steps']) >= 50:
        ma = pd.Series(results['steps']).rolling(50).mean()
        ax.plot(ma, 'r-', linewidth=2)
    ax.set_xlabel('Episode')
    ax.set_ylabel('Steps')
    ax.set_title(f'{name} - 에피소드 길이')
    ax.grid(True, alpha=0.3)

    # 종료 원인 분포
    ax = axes[1, 1]
    counts = Counter(results['results'])
    ax.bar(counts.keys(), counts.values(), color=['green' if k == 'LC_complete' else 'red' for k in counts.keys()])
    ax.set_xlabel('Termination Reason')
    ax.set_ylabel('Count')
    ax.set_title(f'{name} - 종료 원인 분포')
    plt.setp(ax.xaxis.get_majorticklabels(), rotation=45, ha='right')

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, f'{name.lower()}_results.png'), dpi=150)
    plt.close()
    print(f"{name} 개별 결과 저장 완료")


def plot_comparison(sac_results, ppo_results, save_path):
    fig, axes = plt.subplots(2, 2, figsize=(14, 10))

    # 보상 비교
    ax = axes[0, 0]
    sac_ma = pd.Series(sac_results['rewards']).rolling(50).mean()
    ppo_ma = pd.Series(ppo_results['rewards']).rolling(50).mean()
    ax.plot(sac_ma, 'b-', linewidth=2, label='SAC')
    ax.plot(ppo_ma, 'r-', linewidth=2, label='PPO')
    ax.set_xlabel('Episode')
    ax.set_ylabel('Reward (MA50)')
    ax.set_title('보상 비교')
    ax.legend()
    ax.grid(True, alpha=0.3)

    # 성공률 비교
    ax = axes[0, 1]
    sac_sr = pd.Series([1 if r == 'LC_complete' else 0 for r in sac_results['results']]).rolling(50).mean() * 100
    ppo_sr = pd.Series([1 if r == 'LC_complete' else 0 for r in ppo_results['results']]).rolling(50).mean() * 100
    ax.plot(sac_sr, 'b-', linewidth=2, label='SAC')
    ax.plot(ppo_sr, 'r-', linewidth=2, label='PPO')
    ax.set_xlabel('Episode')
    ax.set_ylabel('Success Rate (%)')
    ax.set_title('성공률 비교')
    ax.legend()
    ax.grid(True, alpha=0.3)
    ax.set_ylim(0, 105)

    # 보상 분포 비교
    ax = axes[1, 0]
    ax.hist([sac_results['rewards'], ppo_results['rewards']], bins=30,
            label=['SAC', 'PPO'], color=['blue', 'red'], alpha=0.7)
    ax.set_xlabel('Reward')
    ax.set_ylabel('Count')
    ax.set_title('보상 분포 비교')
    ax.legend()

    # 최종 통계 비교
    ax = axes[1, 1]
    sac_final_sr = sum(1 for r in sac_results['results'][-100:] if r == 'LC_complete')
    ppo_final_sr = sum(1 for r in ppo_results['results'][-100:] if r == 'LC_complete')
    sac_avg = np.mean(sac_results['rewards'][-100:])
    ppo_avg = np.mean(ppo_results['rewards'][-100:])

    x = np.arange(2)
    width = 0.35
    bars1 = ax.bar(x - width/2, [sac_final_sr, sac_avg], width, label='SAC', color='blue', alpha=0.7)
    bars2 = ax.bar(x + width/2, [ppo_final_sr, ppo_avg], width, label='PPO', color='red', alpha=0.7)
    ax.set_ylabel('Value')
    ax.set_title('최종 100 에피소드 비교')
    ax.set_xticks(x)
    ax.set_xticklabels(['성공률 (%)', '평균 보상'])
    ax.legend()

    for bar in bars1 + bars2:
        height = bar.get_height()
        ax.annotate(f'{height:.1f}', xy=(bar.get_x() + bar.get_width()/2, height),
                   xytext=(0, 3), textcoords="offset points", ha='center', fontsize=10)

    plt.tight_layout()
    plt.savefig(os.path.join(save_path, 'comparison_results.png'), dpi=150)
    plt.close()
    print("비교 결과 저장 완료")


def save_summary(sac_results, ppo_results, save_path):
    summary = {
        'SAC': {
            'total_episodes': len(sac_results['rewards']),
            'final_100_avg_reward': np.mean(sac_results['rewards'][-100:]),
            'final_100_success_rate': sum(1 for r in sac_results['results'][-100:] if r == 'LC_complete'),
            'best_reward': max(sac_results['rewards']),
            'total_successes': sum(1 for r in sac_results['results'] if r == 'LC_complete'),
        },
        'PPO': {
            'total_episodes': len(ppo_results['rewards']),
            'final_100_avg_reward': np.mean(ppo_results['rewards'][-100:]),
            'final_100_success_rate': sum(1 for r in ppo_results['results'][-100:] if r == 'LC_complete'),
            'best_reward': max(ppo_results['rewards']),
            'total_successes': sum(1 for r in ppo_results['results'] if r == 'LC_complete'),
        }
    }

    with open(os.path.join(save_path, 'training_summary.pkl'), 'wb') as f:
        pickle.dump({'sac': sac_results, 'ppo': ppo_results, 'summary': summary}, f)

    with open(os.path.join(save_path, 'training_summary.txt'), 'w', encoding='utf-8') as f:
        f.write("="*60 + "\n")
        f.write("SAC vs PPO 학습 결과 요약\n")
        f.write("="*60 + "\n\n")

        for name, stats in summary.items():
            f.write(f"[{name}]\n")
            f.write(f"  총 에피소드: {stats['total_episodes']}\n")
            f.write(f"  최종 100 에피소드 평균 보상: {stats['final_100_avg_reward']:.2f}\n")
            f.write(f"  최종 100 에피소드 성공률: {stats['final_100_success_rate']}%\n")
            f.write(f"  최고 보상: {stats['best_reward']:.2f}\n")
            f.write(f"  총 성공 횟수: {stats['total_successes']}\n\n")

        f.write("="*60 + "\n")
        f.write("결론:\n")
        if summary['SAC']['final_100_success_rate'] > summary['PPO']['final_100_success_rate']:
            f.write("SAC가 이 환경에서 더 우수한 성능을 보임\n")
        else:
            f.write("PPO가 이 환경에서 더 우수한 성능을 보임\n")

    print("요약 저장 완료")
    return summary


# ==================== 메인 함수 ====================
def main():
    network_path = r'D:\D바탕화면\2025.09_석사4기 수업\강화학습\개인연구\RL'

    # 새로운 결과 폴더 생성
    save_path = r'D:\D바탕화면\2025.09_석사4기 수업\강화학습\개인연구\RL\new project'
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    result_path = os.path.join(save_path, f'ppo_only_{timestamp}')
    os.makedirs(result_path, exist_ok=True)

    att = ('Simsec', 'No', 'Speed', "DesSpeed", "Pos", "OrientationAngle", "length",
           'Spacing', "Acceleration", "Lane\\Link", "Lane", 'DistTravTot',
           "TmInNetTot", "VehType", "done", "DesLane")

    num_episodes = 1500

    print("="*60)
    print(f"PPO 학습 시작 (기존 SAC 결과와 비교)")
    print(f"에피소드: {num_episodes}")
    print(f"결과 저장 경로: {result_path}")
    print("="*60)

    # PPO 학습
    Vissim = load_network(network_path, 'LC_test.inpx', 'LC_test.layx')
    env = VissimEnv(Vissim, 1, 100, 640, att, [27, 55], 999)
    env.stop()

    ppo_agent, ppo_results = train_ppo(env, num_episodes, result_path)
    plot_individual_results(ppo_results, 'PPO', result_path)
    env.stop()

    # PPO 결과 저장
    with open(os.path.join(result_path, 'ppo_results.pkl'), 'wb') as f:
        pickle.dump(ppo_results, f)

    print("\n" + "="*60)
    print("PPO 학습 완료!")
    print("="*60)
    ppo_sr = sum(1 for r in ppo_results['results'][-100:] if r == 'LC_complete')
    ppo_avg = np.mean(ppo_results['rewards'][-100:])
    print(f"\n[PPO] 최종 100 에피소드:")
    print(f"  - 성공률: {ppo_sr}%")
    print(f"  - 평균 보상: {ppo_avg:.2f}")
    print(f"\n결과 저장 위치: {result_path}")


if __name__ == "__main__":
    main()
