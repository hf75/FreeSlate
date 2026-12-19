# Isolated PDF script checks

This optional Windows test host exercises selected ISO 32000 clauses with synthetic PDF and FDF documents built in memory. Running the stock reader, PdfCheck, viewer or browser project never starts the helper. Those projects have no reference to the adapter or its interpreter. The separate `PdfScriptCheck` executable accepts only a trusted worker deployment directory. It has no argument for a document, URL or script.

The adapter requires an x64 Windows process on build 19041 or newer with a framework-dependent .NET 10 installation. The tested host used Windows x64 build 26300 and .NET 10.0.14. A Windows sandbox that prohibits creating a nested AppContainer will reject startup. There is no retry with fewer restrictions and no in-process evaluator. These checks cover one constrained interpreter profile. They do not certify arbitrary scripts as safe.

## Reproduce the checks

Use a trusted checkout and deployment directory on a local fixed drive. Run these commands from the repository root.

```powershell
dotnet restore tools/PdfScriptWorker/PdfScriptWorker.csproj --locked-mode
dotnet package list --project tools/PdfScriptWorker/PdfScriptWorker.csproj --vulnerable --include-transitive --no-restore
dotnet build tools/PdfScriptWorker/PdfScriptWorker.csproj -c Release --no-restore
dotnet build tools/PdfScriptCheck/PdfScriptCheck.csproj -c Release
dotnet tools/PdfScriptCheck/bin/Release/net10.0-windows/PdfScriptCheck.dll tools/PdfScriptWorker/bin/Release/net10.0
```

[The worker lock file](../tools/PdfScriptWorker/packages.lock.json) pins [Jint 4.15.3](https://www.nuget.org/packages/Jint/4.15.3) and [Acornima 1.6.2](https://www.nuget.org/packages/Acornima/1.6.2), including their content hashes. Jint uses [BSD-2-Clause](../tools/PdfScriptWorker/Jint-LICENSE.txt) and Acornima uses [BSD-3-Clause](../tools/PdfScriptWorker/Acornima-LICENSE.txt). Both files are copied to the worker output. The worker treats NuGet audit warnings NU1900 to NU1905 as errors. On 19 December 2026 the NuGet.org check of direct and transitive worker packages reported no known vulnerable package. Recheck on each deployment.

## Scope of the synthetic host

| Entry point | Inputs and observable result |
| --- | --- |
| `Actions` | Approve one annotation activation, press, release or continuation at a time. A rendition needs both its own approval and script approval. A fresh realm returns a scalar `event.value` and Boolean `event.rc`. |
| `Document` | Create one host per document. An explicit `CreateViewEvents(host).Show()` can offer named initializers in tree order. They share definitions with later user scripts and K, V, C and F events for a single proposed value. OpenAction and automatic page events stay denied. No field reader or document object crosses the boundary. |
| `FdfActions` | Create one host per explicit import. Approve each Doc, Before, After and AfterPermsReady entry separately. The host shares one realm and one resource budget. The import rolls back field edits on refusal or error. |
| `Slides` | A user-triggered script can choose an exact name from local presentations. The caller retains the decision to start the selected presentation. |
| `Artwork` | Attach before activating a 3D model. One realm supplies initial `nodes` and optional `onFrame(seconds)` updates. Changes may include visibility, opacity and twelve finite affine components. Uninstantiation releases the realm. |
| `RichMedia` | One runtime per annotation session. Script assets run in order following approval of the complete list. `onLoadState` and `onSaveState` exchange bounded text or base64-encoded data. |
| `Commands` | Bind an active 3D instance to one runtime. The core verifies the exact document, annotation, host and target identity. A command invokes a user-defined global function by name with scalar arguments. Built-ins, missing functions, stale sessions and ambiguous targets are rejected. |

The binding names and JSON shapes are the test application's API. The adapter does not implement the complete Acrobat or proprietary 3D scripting APIs. It does not interpret opaque instance data as source. Scripts cannot request a path, launch a program, invoke a URL or access the broker's object model. All results remain untrusted. A caller must dispose each document, import and RichMedia runtime with its session.

## Containment and limits

The [Jint threat model](https://github.com/sebastienros/jint/blob/main/.github/THREAT_MODEL.md) informed the use of a separate process. The worker uses the pinned package's explicit constraints. It exposes no CLR objects or delegates, module loader, file API, shell, browser or network API. Input data enters the realm through a string primitive parsed as JSON. Dynamic imports are rejected while traversing the parsed script. Runtime text compilation through eval and function constructors is disabled.

The broker creates a fresh, zero-capability [Windows AppContainer](https://learn.microsoft.com/en-us/windows/win32/secauthz/implementing-an-appcontainer) profile per worker. A newly created directory grants the container read and execute access to just the five copied deployment files. Existing application outputs and their permissions are unchanged. Only two anonymous pipe handles and an explicit environment block are passed. The broker starts the exact installed .NET executable detached and suspended, assigns a [Windows job](https://learn.microsoft.com/en-us/windows/win32/api/winnt/ns-winnt-jobobject_basic_limit_information) and verifies the low-integrity token, expected SID and zero capabilities before resuming the process. The worker independently verifies the token, job limits, all job UI restrictions and required mitigations before creating Jint or reading source.

The fixed process policy blocks child creation, legacy extension points and loading remote executable images. It does not disable Win32k system calls. That additional mitigation prevented CoreCLR from initializing on the tested host. AppContainer retains Windows platform access and its own temporary profile storage. See [Microsoft's AppContainer isolation model](https://learn.microsoft.com/en-us/windows/win32/secauthz/appcontainer-isolation). OS containment and interpreter limits reduce exposure. They cannot guarantee safety against every runtime or operating-system defect.

| Resource | Bound |
| --- | --- |
| Job | One process, 256 MiB process memory, three seconds of process user-mode CPU, termination on job close |
| Broker | Five seconds of cumulative active pipe exchanges per realm including startup. The broker stops a worker that fails to respond. Time spent waiting for a user's next event is excluded. |
| Interpreter | 100,000 statements, 16 MiB allocation constraint and 750 ms per evaluation. Recursion 32, execution stack 128, array length 65,536, regular expression and promise timeouts 100 ms. |
| Protocol | 64 KiB total UTF-8 program data per realm, 512 KiB per incoming frame, 64 KiB per outgoing frame and up to 512 requests. Duplicate JSON property names are rejected. |
| Payloads | Up to 32 ordered RichMedia programs, 256 node changes per frame, 16 KiB binary or 16,384 text characters per state and 128 command arguments. Individual frames must also fit the protocol budget. |

Only a successfully created profile is deleted. Disposal stops the worker and removes the known staged files, directory and profile. Constructor failures and orderly broker exit invoke cleanup as well. Cleanup errors are reported. Abrupt termination of the broker can prevent disposal and leave a temporary directory or profile behind. The job still has kill-on-close.

## Evidence

Portable regression tests in `tools/PdfCheck` use recording hosts. They establish permission ordering, media instance identity, callback lifetime and field behavior independently of Windows. The separate [synthetic test harness](../tools/PdfScriptCheck/ScriptCheck.cs) exercises the actual interpreter, per-import state, 3D animation frames, typed commands, inaccessible APIs, resource restrictions and recovery. No downloaded or corpus program is executed.

## XFA opening host

Create and dispose one `adapter.XfaOpening(approveEvent)` host per call to [OpenWithXfaRendering](pdf-xfa-regeneration.md). The application makes the separate page replacement decision and can limit approved JavaScript to client events. The isolated occurrence exposes only `this.rawValue`, `this.presence` and `this.instanceIndex`. A calculation produces a scalar and validation or conditional breaks require Boolean results. The opening host refuses FormCalc, including the default language when no content type is supplied. No XFA DOM, remote service, input document object or file handle crosses the process boundary.
