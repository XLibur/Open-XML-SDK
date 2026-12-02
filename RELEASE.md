# Release Process

Packages are published to nuget.org as `XLibur.DocumentFormat.OpenXml`, `.Framework`, `.Linq` and `.Features`, all at one version. Versions come from `v*` git tags through [MinVer](https://github.com/adamralph/minver). The [Release workflow](.github/workflows/release.yml) is the only place that publishes, and it runs only when started by hand.

## Publish a release

1. Make sure the `[Unreleased]` section of CHANGELOG.md lists the user-visible changes. The workflow refuses to release an empty section.
2. In GitHub, open **Actions**, select **Release**, then click **Run workflow** on `main`.
3. Set **kind** to `release` and **version** to the new `MAJOR.MINOR.PATCH` version. The version must be above the latest release tag.
4. Leave **dry-run** selected and start the run. Check the changelog roll in the log and the packages attached to the run.
5. Run the workflow again with **dry-run** cleared.

The workflow rolls `[Unreleased]` into `[X.Y.Z] - date`, commits that to `main`, tags `vX.Y.Z`, pushes the packages to nuget.org, and creates a GitHub Release with the changelog section as its notes.

## Publish a pre-release

1. In GitHub, open **Actions**, select **Release**, then click **Run workflow** on the branch to publish. Any branch is allowed.
2. Set **kind** to `prerelease`.
3. Either set **version** to a pre-release version such as `3.6.0-rc.1`, or leave it empty. When it is empty, MinVer computes the version from the latest tag: the patch number goes up by one, then comes **label**, then the number of commits since that tag. For example, five commits after `v3.6.0` with label `alpha` gives `3.6.1-alpha.0.5`.
4. Clear **dry-run** to publish, or leave it selected to only build and pack.

The workflow tags `v<version>` on the selected commit, pushes the packages to nuget.org, and creates a GitHub pre-release with generated notes. The changelog is not changed.

## If a run fails

Version checks, the changelog roll, the build and the pack all happen before anything is pushed. If one of them fails, no tag or commit is left behind. If the push to nuget.org fails after the tag is pushed, run the publish job again from the failed run. Packages that were already pushed are skipped.

## One-time setup

- On nuget.org, add a trusted publishing policy for the package owner with repository owner `XLibur`, repository `Open-XML-SDK`, workflow file `release.yml` and environment `nuget`.
- In the repository settings, create the `nuget` environment. Add required reviewers to it if releases need approval.

## After the first release

Package validation compares each package with the upstream `DocumentFormat.OpenXml*` 3.5.1 packages. After the first XLibur release, change `PackageValidationBaselineName` and `PackageValidationBaselineVersion` in [src/Directory.Build.targets](src/Directory.Build.targets) to that release, and remove the `CP0003;PKV006` suppression.
