# MITSUBISHI BLOCK TOOL
Tool to help 西山 team of エマール group calculate ブロック of 三菱 from 文化シャッター partner.

## MASK
<p align='center'>
<img src='pic/0.png'></img>
</p>

## INPUT
- Enter the parts of W (`w1`, `w2`, ...) and then the parts of H. W and H are the totals of their parts, and the area is calculated as one W x H rectangle.
- The first part is required. After it, an empty value or `0` ends the list.
- Numbers below 30 are modules of 910 mm (`2.5` = 2275 mm). Numbers from 30 up are millimetres.
- To give millimetres below 30, add `mm` (`25mm`).
- `1,500`, `1500`, full-width `１５００` and decimals like `1500.5` are accepted. Anything else is asked again.

## RESULT
- P (m) = perimeter `(W + H) x 2`, rounded up to a whole metre.
- S (m²) = `W x H`, rounded up to a whole m².
- ブロック (個) = `P + S` plus at least 10 spare, rounded up to a multiple of 30 (20 -> 30, 21 -> 60, 30 -> 60).

## UPDATE
At start the app reads the latest version from `ver/Mitsubishi Block` in the Tynab/Tynab repository.
When it is newer, the app asks first, then downloads the one `.msi` attached to the GitHub release
`v<version>` of this repository and runs it only when its SHA-256 matches the digest GitHub shows for that file.
When the release has no digest, or anything fails, the app keeps running and offers to open the release page.
Network calls time out after 10 seconds, and the download window closes with Esc or Alt+F4.

To publish an update: set the same version in `AssemblyInfo.vb`, the `.vbproj` and the setup project,
build the MSI, create the release `v<version>` with the MSI as its only `.msi` asset, then update `ver/Mitsubishi Block`.

## BUILD
- App: `msbuild "Mitsubishi Block\Mitsubishi Block.vbproj" /p:Configuration=Release` (.NET Framework 4.8.1).
- Tests: `dotnet test "Mitsubishi Block.Tests\Mitsubishi Block.Tests.vbproj"`.
- Installer: build `Mitsubishi Block Setup` in Visual Studio with the Installer Projects extension.
- CI builds the app and runs the tests on every pull request.
