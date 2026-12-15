"""Общий конфиг среды и RSL-RL для PandaPickCube.

Импортируется из train.py и inference.py — изменения здесь
автоматически применяются к обоим скриптам.
"""

from mujoco_playground.config import manipulation_params

ENV_NAME = "PandaPickCube"

# Гиперпараметры сети (меняйте здесь)
ACTOR_HIDDEN_DIMS  = [512, 256, 128]
CRITIC_HIDDEN_DIMS = [512, 256, 128]
ACTIVATION         = "elu"
INIT_NOISE_STD     = 1.0


def build_runner_cfg(obs_size) -> dict:
    """Строит конфиг OnPolicyRunner для RSL-RL 3.x на основе старого Playground cfg."""
    cfg = manipulation_params.rsl_rl_config(ENV_NAME).to_dict()
    policy = cfg.get("policy", {})
    policy.update({
        "actor_hidden_dims": ACTOR_HIDDEN_DIMS,
        "critic_hidden_dims": CRITIC_HIDDEN_DIMS,
        "activation": ACTIVATION,
        "init_noise_std": INIT_NOISE_STD,
    })
    cfg["policy"] = policy
    # MuJoCo Playground supplies the same 66-D state vector to both networks.
    cfg["obs_groups"] = {"policy": ["state"], "critic": ["state"]}
    return cfg
