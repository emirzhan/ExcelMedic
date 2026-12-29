# Third-party notices

ExcelMedic 0.1.0-preview.1 · SPDX-License-Identifier: Apache-2.0

The Windows application, console tool, workbook engine, installer bootstrapper, MSI package definition, bundled example data, translations and artwork are part of this project. The reviewed release contains **no redistributed third-party library, runtime, font file, model, graphic pack or installer engine**. There are no direct or transitive external NuGet packages in the checked project graph. See [LICENSE](LICENSE), [NOTICE](NOTICE), [the software bill of materials](sbom.cdx.json) and [the review procedure](docs/licensing.md).

The following dependencies remain on the user's system or the build machine. Their original terms continue to apply there. Listing them does not grant a right to redistribute them under the project's license.

| Component and source | Use | Terms and distribution |
|---|---|---|
| [.NET Framework 4.8](https://dotnet.microsoft.com/en-us/download/dotnet-framework/net48) or compatible Windows update | Windows desktop, CLI and bootstrapper. WPF, Windows Forms, XML, serialization, ZIP and base libraries. | Microsoft software terms for the installed framework or Windows. Dynamically resolved on Windows. No runtime or framework assemblies included. |
| [Windows Installer 5.0](https://learn.microsoft.com/en-us/windows/win32/msi/released-versions-of-windows-installer) | Installs the project-authored MSI on supported Windows systems. | Windows component. No copy of the engine, Windows SDK or cabinet utilities shipped. |
| [Windows fonts](https://learn.microsoft.com/en-us/typography/fonts/font-faq) | Rendering by family name, including Segoe UI. Screenshots show rendered application output. | Uses locally available fonts. No embedded or distributed font files. |
| [.NET 10](https://github.com/dotnet/runtime/tree/v10.0.9) | Separate portable source target for running the CLI on a user-installed .NET runtime. | [Microsoft licensing information](https://github.com/dotnet/core/blob/main/license-information.md) covers platform-specific terms, MIT-licensed code and other notices. No .NET 10 runtime, native application host or runtime pack in the Windows release. |
| [.NET SDK 10.0.301](https://github.com/dotnet/sdk), [PowerShell](https://github.com/PowerShell/PowerShell), [Python standard library](https://docs.python.org/3/license.html) | Developer tooling for compilation, packaging, verification and synthetic examples. | Build and test tools only, subject to their respective installation terms. No tool distribution. |

Review a changed dependency graph and all published assets before a new release. Self-contained .NET deployments, third-party packages, bundled runtimes or a new installer engine require a new inventory and any applicable license texts and copyright notices.
