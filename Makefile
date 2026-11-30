# Test, seed and live targets for microsoft-teams-v2.
#   make test                                  offline pytest with a coverage gate (no tenant)
#   make seed INSTANCE=<alias>                 idempotent: ensures the scratch team and channel, resolves two lab users
#   make live INSTANCE=<alias>                 live run on one box (instance is required)
#   make live-lifecycle INSTANCE=<alias>       per-run create/delete lifecycle (tools/live_sweep.py)
# Credentials for the app registration load from an envrun file (never printed):
#   make live INSTANCE=<alias> LIVE_ENV=~/path/to/.env.m365
# Setup: see README "Setting up a test environment".

VENV ?= .venv
PY ?= python3
PYTHON := $(VENV)/bin/python
PYFSR ?= pyfsr
FSRPB ?= fsrpb
# Offline gate: the suite runs the bot listener, the Bot Framework path and the Graph client against
# fakes (tests/fakes.py, tests/listener_loader.py), so the gate is the full 80% used by the other connectors.
COV_MIN ?= 80
INSTANCE ?=
LIVE_ENV ?=
TEAMS_OWNER_PREFIX ?=
TEAMS_MEMBER_PREFIX ?=
TEAMS_PROTECTED_PREFIXES ?=

ENVRUN := $(if $(LIVE_ENV),envrun $(LIVE_ENV) --,)

.PHONY: setup test seed live live-lifecycle live-branches playbooks

setup: $(VENV)/.installed

$(VENV)/.installed: requirements-dev.txt
	$(PY) -m venv $(VENV)
	$(VENV)/bin/pip install -q -r requirements-dev.txt pytest-cov $(PYFSR)
	@touch $@

test: setup
	$(PYTHON) -m pytest -q --cov=. --cov-config=.coveragerc --cov-report=term --cov-fail-under=$(COV_MIN)

seed: setup
	@test -n "$(INSTANCE)" || { echo "usage: make seed INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) TEAMS_OWNER_PREFIX="$(TEAMS_OWNER_PREFIX)" \
		TEAMS_MEMBER_PREFIX="$(TEAMS_MEMBER_PREFIX)" TEAMS_PROTECTED_PREFIXES="$(TEAMS_PROTECTED_PREFIXES)" \
		$(PYTHON) tools/seed_teams.py --instance $(INSTANCE)

live: setup
	@test -n "$(INSTANCE)" || { echo "usage: make live INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env $(PYTHON) -m pyfsr.connector_live --instance $(INSTANCE)

# Rebuild the bundled sample playbooks (playbooks/playbooks.json) from the YAML with the fsrpb CLI.
playbooks: setup
	$(PYTHON) tools/build_playbooks.py --fsrpb $(FSRPB)

# Per-run create and delete lifecycle (users, groups, clone, meetings); see tools/live_sweep.py.
SWEEP_SCRATCH ?= $(HOME)/fsr-live-scratch/microsoft-teams

live-lifecycle: setup
	@test -n "$(INSTANCE)" || { echo "usage: make live-lifecycle INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) TEAMS_OWNER_PREFIX="$(TEAMS_OWNER_PREFIX)" \
		TEAMS_MEMBER_PREFIX="$(TEAMS_MEMBER_PREFIX)" \
		$(PYTHON) tools/live_sweep.py --scratch "$(SWEEP_SCRATCH)" --instance $(INSTANCE)

# SOC and NOC Forms branches: child-prompt answering (see tools/live_branches.py). BRANCHES=<names> limits the run.
live-branches: setup
	@test -n "$(INSTANCE)" || { echo "usage: make live-branches INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) $(PYTHON) tools/live_branches.py --scratch "$(SWEEP_SCRATCH)" --instance $(INSTANCE) --only "$(BRANCHES)"
