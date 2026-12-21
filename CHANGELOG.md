# CHANGELOG



## [v1.1.1](https://github.com/dornech/utils-COMobjects/releases/tag/v1.1.1)  (2026-12-21) 

### Features

- Template improvements and fixes - allow browser tests in GitHub Action by adding optional Chrome installer action
(['3e62030'](https://github.com/dornech/utils-COMobjects/commit/3e620303b088b841726e23dc9f79f512a2e30465))
- Template improvements - reorganize/group tests, dependency check in pre-commit
(['e5a2f4e'](https://github.com/dornech/utils-COMobjects/commit/e5a2f4e5f03d6b5e7c64e6b7d2df1495f4b61903))

### Bug fixes

- Adjustment new ruff-version (RUF105)
(['747334e'](https://github.com/dornech/utils-COMobjects/commit/747334ec127876d904771e5d99fbadfb273e58c1))
- Adjust release-drafter.yml and draft.yml for v8 of GitHub release-drafter
(['4839d00'](https://github.com/dornech/utils-COMobjects/commit/4839d00e98dc40c3afc61a11be7f36ef0792cef0))
- Update github.com/maresb/hatch-vcs-footgun-example to version 2.0 - fix test_version.py
(['072c01e'](https://github.com/dornech/utils-COMobjects/commit/072c01ed431d062954e3819d4f2f92365098c8e3))
- Update github.com/maresb/hatch-vcs-footgun-example to version 2.0 - fix version.py
(['1bf3d3b'](https://github.com/dornech/utils-COMobjects/commit/1bf3d3b1f3107f80092719853bd5aa403a888f94))
- Update github.com/maresb/hatch-vcs-footgun-example to version 2.0
(['1b7c970'](https://github.com/dornech/utils-COMobjects/commit/1b7c97082affd4b8d78b6444d4e17380c4c5b489))
- Add "fetch-depth: 0" to checkout macro in GitHub Actions
(['b8d3918'](https://github.com/dornech/utils-COMobjects/commit/b8d391859df10ae7cd4542b48b2057e040a44b27))
- No testcases marked local considered in GitHub Action for build-test
(['925505a'](https://github.com/dornech/utils-COMobjects/commit/925505a56acce1b520e61573ca77c87aad8933ea))
- Optimize GitHub actions resource usage, avoid especially very expensive macOS-actions
(['7f538e4'](https://github.com/dornech/utils-COMobjects/commit/7f538e410b49a9ac5180a689b1fe7dbf9b226cab))
- Adjust minimum Python version to 3.11 and other fixes
(['05a7d9e'](https://github.com/dornech/utils-COMobjects/commit/05a7d9e17d240f83eb9f9b6dedf4ba6840022b1e))
- Update version.py
(['de57848'](https://github.com/dornech/utils-COMobjects/commit/de57848b72070b539c3285a1f7090136b8c86ea4))
- Correct commitizen config
(['6159eef'](https://github.com/dornech/utils-COMobjects/commit/6159eefb7fd6007a020cbb77e08369f516629158))

### Testing


### Build system

- **deps**: Bump release-drafter/release-drafter from 7 to 8
 (['865f73d'](https://github.com/dornech/utils-COMobjects/commit/865f73da10c4a32c37d8ac14c3d9b2423be8976d))
- **deps**: Bump crazy-max/ghaction-github-labeler from 6.0.0 to 7.0.0
 (['56de892'](https://github.com/dornech/utils-COMobjects/commit/56de892875de3be6feea3fddf180efde43ba3d34))
- **deps**: Fix dependabot.yml to avoid errors during execution
 (['97b6a1e'](https://github.com/dornech/utils-COMobjects/commit/97b6a1ea75237170006bedd72c8a17a19ef8f342))
- **deps**: Bump sigstore/gh-action-sigstore-python from 3.4.0 to 3.5.0
 (['74522d0'](https://github.com/dornech/utils-COMobjects/commit/74522d0e4bdc173b0fb907019d1e698a9eaa5dd7))
- **deps**: Bump actions/setup-python from 6 to 7
 (['27c0232'](https://github.com/dornech/utils-COMobjects/commit/27c02324c0646e60417b8ff01f82f9c2e11eb9d2))
- **deps**: Bump actions/checkout from 6 to 7
 (['2f67afb'](https://github.com/dornech/utils-COMobjects/commit/2f67afbbf70f68a480caf3eb5c0be32ca429f6bf))

### Chores

- Disable new docsig rules SIG305, SIG306 in pyproject.toml
(['50343db'](https://github.com/dornech/utils-COMobjects/commit/50343db2dc6e14a76c9438b502e8d4c1439f5bc0))

## [v1.1.0](https://github.com/dornech/utils-COMobjects/releases/tag/v1.1.0)  (2026-06-18) 

### Features

- Switch from mkdocs and mkdocs-theme material to properdocs with theme materialx
(['484b309'](https://github.com/dornech/utils-COMobjects/commit/484b30916aafd3293d31f16d9ef538d89d3d8ca7))

### Bug fixes

- Corrections of GitHub Actions related to problem with Cairo library
(['5dfe77c'](https://github.com/dornech/utils-COMobjects/commit/5dfe77c7d52fbe25c7cd0aaef95d53c36b4b03be))
- Corrections and edits related to Python version
(['4b628b1'](https://github.com/dornech/utils-COMobjects/commit/4b628b1240048a34191c9a615456f4a44f07bff0))
- Update type annotations - do not use Callable, Optional and Union from typing.py any longer
(['e0db0a1'](https://github.com/dornech/utils-COMobjects/commit/e0db0a16222f68abb4ca8df6f340c84cde9e1032))
- Clean-up __init__.py
(['ce3ad27'](https://github.com/dornech/utils-COMobjects/commit/ce3ad2760675c18ff1e642c1e13f367a233a4896))

### Build system

- **deps**: Bump sigstore/gh-action-sigstore-python from 3.3.0 to 3.4.0
 (['e34cd2e'](https://github.com/dornech/utils-COMobjects/commit/e34cd2e312b633337d469e0e92c44c5294720adb))
- **deps**: Bump codecov/codecov-action from 6 to 7
 (['a1a17f9'](https://github.com/dornech/utils-COMobjects/commit/a1a17f90ec2f04d9199a9d6ce75d2eda90fa0cec))
- **deps**: Bump actions/upload-pages-artifact from 4 to 5
 (['391f62f'](https://github.com/dornech/utils-COMobjects/commit/391f62fb5794fd45df66ff16c3965a3778cee1cf))
- **deps**: Bump sigstore/gh-action-sigstore-python from 3.2.0 to 3.3.0
 (['b06f7ef'](https://github.com/dornech/utils-COMobjects/commit/b06f7ef396138c2c3f23f62b4f91b6a8bb3b906a))
- **deps**: Bump codecov/codecov-action from 5 to 6
 (['84e0eb6'](https://github.com/dornech/utils-COMobjects/commit/84e0eb67564515c170f1186bcf82a952d3d17c7a))
- **deps**: Bump actions/deploy-pages from 4 to 5
 (['10dd5f6'](https://github.com/dornech/utils-COMobjects/commit/10dd5f68d05a33e85b65b9d51d2b672a7af694b0))
- **deps**: Bump release-drafter/release-drafter from 6 to 7
 (['f6dcb3d'](https://github.com/dornech/utils-COMobjects/commit/f6dcb3d4e2db1b3025f88deb57755ed4a03b5ecd))
- **deps**: Bump actions/download-artifact from 7 to 8
 (['9f0cf1d'](https://github.com/dornech/utils-COMobjects/commit/9f0cf1d263821618882d655d7887296cd9abefa0))
- **deps**: Bump actions/upload-artifact from 6 to 7
 (['f315550'](https://github.com/dornech/utils-COMobjects/commit/f3155504aca3a9772504e515df0ea60b5bd96152))
- **deps**: Bump crazy-max/ghaction-github-labeler from 5.3.0 to 6.0.0
 (['a362ee0'](https://github.com/dornech/utils-COMobjects/commit/a362ee05096bb88764b273ffe4e53f3869dae501))
- **deps**: Bump actions/download-artifact from 6 to 7
 (['91932fc'](https://github.com/dornech/utils-COMobjects/commit/91932fce4a984277a98dd5fff423479087bf696f))
- **deps**: Bump actions/upload-artifact from 5 to 6
 (['632506e'](https://github.com/dornech/utils-COMobjects/commit/632506ef13860019d27003a97900bc2599f8c228))
- **deps**: Bump actions/checkout from 5 to 6
 (['a870aee'](https://github.com/dornech/utils-COMobjects/commit/a870aee2836b06abfa1ebce21a0052df5574c3d6))
- **deps**: Bump sigstore/gh-action-sigstore-python from 3.1.0 to 3.2.0
 (['de1d683'](https://github.com/dornech/utils-COMobjects/commit/de1d6837638d142ff193377793ad84c79bcbe63f))
- Update pyproject.toml and GitHub Action for tests - minimum Python version 3.10
(['39f8a4b'](https://github.com/dornech/utils-COMobjects/commit/39f8a4b8b4206f8c0bedd37eff4e9117fda4a7db))
- **deps**: Bump actions/download-artifact from 5 to 6
 (['2fd47e6'](https://github.com/dornech/utils-COMobjects/commit/2fd47e69b8aab0f25b938fe2a71c9f4701f78293))
- **deps**: Bump sigstore/gh-action-sigstore-python from 3.0.1 to 3.1.0
 (['a0466ed'](https://github.com/dornech/utils-COMobjects/commit/a0466edde371d263f5d76a2d16abe79387be449b))
- **deps**: Bump actions/upload-artifact from 4 to 5
 (['78447b5'](https://github.com/dornech/utils-COMobjects/commit/78447b592c5f13fc0132c68e84fbb646a2141af1))
- Additional GitHub action - test documentation build
(['6ceb6da'](https://github.com/dornech/utils-COMobjects/commit/6ceb6da512cc9af02d5ede11dbbd384ca0b50a1c))


## [v1.0.0](https://github.com/dornech/utils-COMobjects/releases/tag/v1.0.0)  (2025-10-28) 

### Features

- Include new version of hatch-vcs-footgun
(['ac09b66'](https://github.com/dornech/utils-COMobjects/commit/ac09b66d4b7f1e79c10ec175015fdb1d96d1c4cf))

### Bug fixes

- Final corrections and clean-up before publication
(['0b1a273'](https://github.com/dornech/utils-COMobjects/commit/0b1a273552ea0fec55b41fb4cd6ca87db32b132c))
- Platform dependency windows only
(['f8509c7'](https://github.com/dornech/utils-COMobjects/commit/f8509c737986ff776bfe89dad6a044d493ce61d7))
- Adjustments for commitizen tool-chain
(['7c838b9'](https://github.com/dornech/utils-COMobjects/commit/7c838b9db7e6537669b307bb8908e37cae73868f))
- Correct .pre-commit-config.yaml
(['2b902a2'](https://github.com/dornech/utils-COMobjects/commit/2b902a216d9aa6886d4b3545beda0d9502fd6a67))
- Re-alignment with the-hatchlor-enhanced /2.
(['bbba17d'](https://github.com/dornech/utils-COMobjects/commit/bbba17da948bc247f979f866dc36776b42a2db9b))
- Cleanup
(['b73319d'](https://github.com/dornech/utils-COMobjects/commit/b73319de08e5b3b07640c9d049d0820a67fdbfd7))
- Cruft settings
(['23d9920'](https://github.com/dornech/utils-COMobjects/commit/23d992091265242e303483bdc0dc59d2d5e47bd1))
- Re-alignment with the-hatchlor-enhanced
(['f91e103'](https://github.com/dornech/utils-COMobjects/commit/f91e103cd1e7d78880b4855326094b21e5c4b7f9))
- Commit after clean-up
(['043f3eb'](https://github.com/dornech/utils-COMobjects/commit/043f3eb1ae5eb11f3525dfe69ac40e167f7ac7f2))

### Build system

- **deps**: Bump codecov/codecov-action from 4 to 5
 (['d0456b2'](https://github.com/dornech/utils-COMobjects/commit/d0456b2188c7dee657779b0eabdf06df77826c7b))
- Initial commit
(['0f5d560'](https://github.com/dornech/utils-COMobjects/commit/0f5d560b9bb73a4735cdc6fed1813b88c3df993b))

### Initial commit

