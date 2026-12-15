"""Adapter from the Playground v0.0.5 wrapper API to RSL-RL 3.x."""

from __future__ import annotations


def patch_playground_wrapper(wrapper_torch) -> None:
    """Expose observations as TensorDicts, as expected by RSL-RL 3.x.

    Playground v0.0.5's wrapper returns a tensor (and, from get_observations,
    a tuple). RSL-RL 3.3 resolves actor/critic observation groups from a
    TensorDict. This narrow adapter keeps the original stepping and adds the
    named `state` group.
    """
    from tensordict import TensorDict

    cls = wrapper_torch.RSLRLBraxWrapper
    if getattr(cls, "_rslrl3_compat_applied", False):
        return

    original_step = cls.step
    original_get_observations = cls.get_observations

    def step(self, action):
        obs, rewards, dones, extras = original_step(self, action)
        if not isinstance(obs, TensorDict):
            obs = TensorDict({"state": obs}, batch_size=[self.num_envs])
        return obs, rewards, dones, extras

    def get_observations(self):
        result = original_get_observations(self)
        if isinstance(result, TensorDict):
            return result
        obs, extras = result if isinstance(result, tuple) else (result, {})
        if isinstance(obs, TensorDict):
            return obs
        groups = {"state": obs}
        critic_obs = extras.get("observations", {}).get("critic") if extras else None
        if critic_obs is not None:
            groups["privileged_state"] = critic_obs
        return TensorDict(groups, batch_size=[self.num_envs])

    cls.step = step
    cls.get_observations = get_observations
    cls._rslrl3_compat_applied = True
