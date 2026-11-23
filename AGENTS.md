
## Multi-agent Coordination

- The agent in the user conversation is the coordinator. It owns planning, delegation, review, integration, verification and the final user report. Worker agents do not inherit this role; a change of coordinator requires explicit user instruction.
- Worker assignment preference: Antigravity, Codex, Claude Follow explicit per-task assignments when the user requests an exception.
- Use Orca for supervised multi-agent work. Preferred workers are Codex and Antigravity; discover installed Orca agent IDs before launching rather than assuming the label is a valid launcher. Load the version-matched `orca-cli` and `orchestration` guides and follow their task/dispatch lifecycle. Do not substitute built-in subagents for requested Orca workers.