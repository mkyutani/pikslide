# Contributing

Every change reaches `main` through a pull request that closes an issue.
`main` takes no direct push: a ruleset on it, which no one bypasses,
merges a pull request only once CI passes on a branch up to date with
`main`, and only by rebasing or squashing it, so that its history stays
a straight line.

1. Open an issue that says what's wrong or wanted, or take an open one.
2. Branch from `main` as it is on GitHub, naming the branch for the
   issue: `git fetch && git switch -c 57-short-name origin/main`.
3. Commit there. A commit message says what changed and why, as the
   history does.
4. Push the branch (`git push -u origin 57-short-name`) and open a pull
   request whose description says `Closes #57`. CI runs the tests on
   Linux and Windows, and checks that the description closes an issue.
   macOS, whose runners can be long in coming, tests a change once it
   is on `main`, and every week. For a change to fonts or paths, which
   macOS finds and writes its own way, run it on the branch too:
   `gh workflow run test.yml --ref 57-short-name`.
5. Once CI passes, rebase-merge it:
   `gh pr merge --rebase --delete-branch`. Squash-merge
   (`--squash`) a branch whose commits are steps on the way rather than
   changes of their own. If `main` has moved on meanwhile, rebase the
   branch onto it first (`git rebase origin/main`, then
   `git push --force-with-lease`).
6. Bring your `main` up to date: `git switch main && git pull --ff-only`.

To work on pikslide, clone the repository and use
[uv](https://docs.astral.sh/uv/): `uv run pikslide ...` runs the clone
with no install step, and `uv tool install .` installs it as the
`pikslide` command. The layout stage's simplifications are listed in the
docstring of `src/pikslide/pik/layout.py`.

The tests, as CI runs them:

```sh
uv run --locked pytest
uv run --locked --package pikslide-mcp --group dev pytest pikslide-mcp/tests
```

## Releasing

A release is a change like the others: an issue, a branch that bumps the
version, and its pull request. `python scripts/bump_version.py X.Y.Z`
sets the version of pikslide, pikslide-mcp and the plugin, which share
one, and then `uv lock` takes it into the lock file. Which number it
bumps follows README's *Versions*: a patch for fixes alone, a minor
release for anything else. The bump's commit message, the release's
notes, says which, and lists what a diagram may find changed. Once that
is merged, tag the commit on `main` and push the tag:

```sh
git switch main && git pull --ff-only
git tag v0.8.0 && git push origin v0.8.0
```

[release.yml](.github/workflows/release.yml) checks that the tag is on a
commit on `main`, tests and builds it, publishes pikslide and
pikslide-mcp to TestPyPI and then, once a reviewer approves the `pypi`
environment, to PyPI, and makes the GitHub release. A `v*` tag, once
pushed, can't be deleted or moved: a ruleset keeps it where the release
was made from.

## Claude Code

A Claude Code session in this repository runs
[.claude/hooks/guard_main.py](.claude/hooks/guard_main.py) before each
shell command (`.claude/settings.json`). It stops what the ruleset would
refuse, before it is tried: a commit, merge, cherry-pick, revert, am or
rebase on `main`, a push to `main`, a pull request merged with a merge
commit or `--admin`. It also stops changes to the ruleset, the branch
protection and the repository's merge settings, which only the
maintainer makes.
