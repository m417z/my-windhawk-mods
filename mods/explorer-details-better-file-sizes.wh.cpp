// ==WindhawkMod==
// @id              explorer-details-better-file-sizes
// @name            Better file sizes in Explorer details
// @description     Enhances file size display in Explorer details with folder sizes, human-readable units (MB/GB), and optional IEC notation (KiB/MiB)
// @version         1.6
// @author          m417z
// @github          https://github.com/m417z
// @twitter         https://twitter.com/m417z
// @homepage        https://m417z.com/
// @include         *
// @exclude         conhost.exe
// @exclude         Plex*.exe
// @exclude         backgroundTaskHost.exe
// @exclude         LockApp.exe
// @exclude         SearchHost.exe
// @exclude         ShellExperienceHost.exe
// @exclude         StartMenuExperienceHost.exe
// @exclude         msedgewebview2.exe
// @exclude         windhawk.exe
// @exclude         windhawk-ui.exe
// @exclude         *\UI\VSCodium.exe
// @compilerOptions -lole32 -loleaut32 -lpropsys
// ==/WindhawkMod==

// Source code is published under The GNU General Public License v3.0.
//
// For bug reports and feature requests, please open an issue here:
// https://github.com/ramensoftware/windhawk-mods/issues
//
// For pull requests, development takes place here:
// https://github.com/m417z/my-windhawk-mods

// ==WindhawkModReadme==
/*
# Better file sizes in Explorer details

![Screenshot](https://i.imgur.com/aEaxCWe.png)

This mod offers the following optional improvements to file sizes in File
Explorer's details view:

## Show folder sizes

Explorer doesn't show folder sizes. The mod adds this ability, which can be
enabled in the mod settings using one of the following methods:

### Via "Everything" integration

[Everything](https://www.voidtools.com/) is a search engine that locates files
and folders by filename instantly for Windows. It's a great tool which is useful
on its own, but it can also be used with this mod to instantly get folder sizes
without having to calculate them manually.

To show folder sizes via "Everything" integration:

* [Download](https://www.voidtools.com/downloads/) and install "Everything".
  * Note that the integration won't work with the Lite version.
* Enable folder size indexing in "Everything":
  * Open **"Everything"**.
  * From the Tools menu, click **Options**.
  * Click the **Indexes** tab.
  * Check **Index file size**.
  * Check **Index folder size**.
  * Click **OK**.
* Set **Show folder sizes** in the mod's settings to **Enabled via "Everything"
  integration**.

#### Notes

* "Everything" must be running for the integration to work.
* Both "Everything" 1.4 and [1.5
  Beta](https://www.voidtools.com/forum/viewtopic.php?t=9787) are supported.
  With version 1.5.0.1384a or newer, the mod uses the new [Everything
  SDK3](https://www.voidtools.com/forum/viewtopic.php?t=15853), which results in
  a much faster folder size query (can be around 20x faster).

### Calculated manually

If you prefer to avoid installing "Everything", you can enable folder sizes and
have them calculated manually. Since calculating folder sizes can be slow, it's
not enabled by default, and there's an option to enable it only while holding
the Shift key.

### Calculated on click

With this option, folders show a small "calculate" icon in the Size column
instead of a size. Clicking the icon calculates the size of that folder in the
background. While calculating, a spinner is shown along with the size counted
so far, which keeps growing until the calculation is done. Calculated sizes are
remembered until Explorer is restarted.

## Mix files and folders when sorting by size

When sorting by size, files end up in one separate chunk, and folders in
another. That's the default Explorer behavior, which also applies when sorting
by other columns. This option changes sorting by size to disable this
separation.

## File size units

Explorer shows file sizes in KBs in details. Starting with update KB5101684,
Windows 11 is gradually switching to MB/GB for large files. The mod can use
MB/GB for large files regardless of the Windows version, or keep the sizes in
KBs.

## Use IEC terms

Use the International Electronic Commission terms: KB → KiB, MB → MiB, GB → GiB.

For a curious read on the topic, check out the following old (2009) blog post by
a Microsoft employee: [Why does Explorer use the term KB instead of
KiB?](https://devblogs.microsoft.com/oldnewthing/20090611-00/?p=17933).
*/
// ==/WindhawkModReadme==

// ==WindhawkModSettings==
/*
- calculateFolderSizes: disabled
  $name: Show folder sizes
  $description: >-
    The recommended option to enable folder sizes is via "Everything"
    integration. Refer to the mod description for the steps of installing and
    configuring "Everything".

    An alternative option is to calculate folder sizes manually. This can be
    slow, and there's an option to enable it only while holding the Shift key.
    In this case, folder sizes will only be shown if the Shift key is held when
    the list is loaded or refreshed. For example, select a folder, hold Shift
    and press Enter to navigate to it. Another example: hold Shift and click
    refresh, back or forward.

    With the "on click" option, folders show an icon in the Size column, and
    clicking it calculates the size of that folder in the background.
  $options:
  - disabled: Disabled
  - everything: Enabled via "Everything" integration
  - always: Enabled, calculated manually (can be slow)
  - withShiftKey: Enabled, calculated manually while holding the Shift key
  - onClick: Enabled, calculated manually when clicking the size cell
- onClickIcon: "↻"
  $name: Icon for folders with no calculated size
  $description: >-
    Only used with the "on click" option. The text shown in the Size column of
    folders whose size wasn't calculated yet
- sortSizesMixFolders: true
  $name: Mix files and folders when sorting by size
  $description: >-
    By default, folders are kept separately from files when sorting
- disableKbOnlySizes: "1"
  $name: File size units
  $description: >-
    Older Windows versions always show sizes in KBs, newer Windows 11 versions
    use MB/GB for large files
  $options:
  - 0: Windows default
  - 1: MB/GB for large files
  - alwaysKb: Always KB
- useIecTerms: false
  $name: Use IEC terms
  $description: >-
    Use the International Electronic Commission terms, such as KiB instead of KB
*/
// ==/WindhawkModSettings==

#include <windhawk_utils.h>

#include <algorithm>
#include <atomic>
#include <map>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

using namespace std::string_view_literals;

#include <initguid.h>

#include <comutil.h>
#include <ntstatus.h>
#include <propsys.h>
#include <shlobj.h>
#include <shobjidl.h>
#include <shtypes.h>
#include <uiautomation.h>
#include <windowsx.h>
#include <winrt/base.h>

enum class CalculateFolderSizes {
    disabled,
    everything,
    withShiftKey,
    always,
    onClick,
};

enum class FileSizeUnits {
    windowsDefault,
    mbGbForLargeFiles,
    alwaysKb,
};

struct {
    CalculateFolderSizes calculateFolderSizes;
    bool sortSizesMixFolders;
    FileSizeUnits fileSizeUnits;
    bool useIecTerms;
    std::wstring onClickIcon;
} g_settings;

bool g_isEverything;
HMODULE g_propsysModule;
std::atomic<int> g_hookRefCount;

thread_local bool g_inCRecursiveFolderOperation_Prepare;
thread_local bool g_inCRecursiveFolderOperation_Do;
thread_local bool g_inCDefCollection_Item_GetValue_Size;
thread_local bool g_inCalculateFolderSize;

auto hookRefCountScope() {
    g_hookRefCount++;
    return std::unique_ptr<decltype(g_hookRefCount),
                           void (*)(decltype(g_hookRefCount)*)>{
        &g_hookRefCount, [](auto hookRefCount) { (*hookRefCount)--; }};
}

// The partial version of the Everything SDK below and some of the code for
// querying Everything are based on code from SizeES: A Plugin for Fast,
// Persistent FolderSizes in x2 via Everything Search.
// https://forum.zabkat.com/viewtopic.php?t=12326

#pragma region everything_sdk
// clang-format off

//
// Copyright (C) 2024 David Carpenter / voidtools
//
// Permission is hereby granted, free of charge,
// to any person obtaining a copy of this software
// and associated documentation files (the "Software"),
// to deal in the Software without restriction,
// including without limitation the rights to use,
// copy, modify, merge, publish, distribute, sublicense,
// and/or sell copies of the Software, and to permit
// persons to whom the Software is furnished to do so,
// subject to the following conditions:
//
// The above copyright notice and this permission notice shall be
// included in all copies or substantial portions of the Software.
//
// THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
// EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES
// OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT.
// IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM,
// DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT,
// TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE
// SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
//

// This is an edited version (required code only) of the file in the original Everything 1.5 SDK
// https://www.voidtools.com/forum/viewtopic.php?t=15853

#ifndef EVERYTHING3_BYTE
#define EVERYTHING3_BYTE		BYTE
#endif

#ifndef EVERYTHING3_CHAR
#define EVERYTHING3_CHAR		CHAR
#endif

#ifndef EVERYTHING3_WORD
#define EVERYTHING3_WORD		WORD
#endif

#ifndef EVERYTHING3_DWORD
#define EVERYTHING3_DWORD		DWORD
#endif

#ifndef EVERYTHING3_INT32
#define EVERYTHING3_INT32		__int32
#endif

#ifndef EVERYTHING3_UINT64
#define EVERYTHING3_UINT64		unsigned __int64
#endif

#ifndef EVERYTHING3_SIZE_T
#define EVERYTHING3_SIZE_T		SIZE_T
#endif

#ifndef EVERYTHING3_BOOL
#define EVERYTHING3_BOOL		BOOL
#endif

#ifndef EVERYTHING3_WCHAR
#define EVERYTHING3_WCHAR		WCHAR
#endif

#define EVERYTHING3_DWORD_MAX							0xffffffff
#define EVERYTHING3_UINT64_MAX							0xffffffffffffffffULL

#define EVERYTHING3_OK									0
#define EVERYTHING3_ERROR_OUT_OF_MEMORY					0xE0000001
#define EVERYTHING3_ERROR_IPC_PIPE_NOT_FOUND			0xE0000002
#define EVERYTHING3_ERROR_DISCONNECTED					0xE0000003
#define EVERYTHING3_ERROR_INVALID_PARAMETER				0xE0000004
#define EVERYTHING3_ERROR_BAD_REQUEST					0xE0000005
#define EVERYTHING3_ERROR_CANCELLED						0xE0000006
#define EVERYTHING3_ERROR_PROPERTY_NOT_FOUND			0xE0000007
#define EVERYTHING3_ERROR_SERVER						0xE0000008
#define EVERYTHING3_ERROR_INVALID_COMMAND				0xE0000009
#define EVERYTHING3_ERROR_BAD_RESPONSE					0xE000000A
#define EVERYTHING3_ERROR_INSUFFICIENT_BUFFER			0xE000000B
#define EVERYTHING3_ERROR_SHUTDOWN						0xE000000C

typedef EVERYTHING3_BYTE EVERYTHING3_UTF8;
typedef struct _everything3_client_s EVERYTHING3_CLIENT;

#ifndef EVERYTHING3_API
#define EVERYTHING3_API //__stdcall
#endif

EVERYTHING3_CLIENT *EVERYTHING3_API Everything3_ConnectW(const EVERYTHING3_WCHAR *instance_name);
EVERYTHING3_BOOL EVERYTHING3_API Everything3_ShutdownClient(EVERYTHING3_CLIENT *client);
EVERYTHING3_BOOL EVERYTHING3_API Everything3_DestroyClient(EVERYTHING3_CLIENT *client);

EVERYTHING3_UINT64 EVERYTHING3_API Everything3_GetFolderSizeFromFilenameW(EVERYTHING3_CLIENT *client, const EVERYTHING3_WCHAR *lpFilename);

//
// Copyright (C) 2024 David Carpenter / voidtools
//
// Permission is hereby granted, free of charge,
// to any person obtaining a copy of this software
// and associated documentation files (the "Software"),
// to deal in the Software without restriction,
// including without limitation the rights to use,
// copy, modify, merge, publish, distribute, sublicense,
// and/or sell copies of the Software, and to permit
// persons to whom the Software is furnished to do so,
// subject to the following conditions:
//
// The above copyright notice and this permission notice shall be
// included in all copies or substantial portions of the Software.
//
// THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND,
// EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES
// OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT.
// IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM,
// DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT,
// TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE
// SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
//

// This is an edited version (required code only) of the file in the original Everything 1.5 SDK
// https://www.voidtools.com/forum/viewtopic.php?t=15853

// #define WIN32_LEAN_AND_MEAN

// #include <windows.h>

// #include "Everything3.h"

#define _EVERYTHING3_WCHAR_BUF_STACK_SIZE					MAX_PATH
#define _EVERYTHING3_UTF8_BUF_STACK_SIZE					MAX_PATH
#define _EVERYTHING3_CONNECT_BUSY_TIMEOUT					30000

// IPC pipe commands.
#define _EVERYTHING3_COMMAND_GET_FOLDER_SIZE				18

// IPC pipe responses
#define _EVERYTHING3_RESPONSE_OK_MORE_DATA					100
#define _EVERYTHING3_RESPONSE_OK							200
#define _EVERYTHING3_RESPONSE_ERROR_BAD_REQUEST				400
#define _EVERYTHING3_RESPONSE_ERROR_CANCELLED				401
#define _EVERYTHING3_RESPONSE_ERROR_NOT_FOUND				404
#define _EVERYTHING3_RESPONSE_ERROR_OUT_OF_MEMORY			500
#define _EVERYTHING3_RESPONSE_ERROR_INVALID_COMMAND			501

typedef struct _everything3_wchar_buf_s {
	EVERYTHING3_WCHAR *buf;
	SIZE_T length_in_wchars;
	SIZE_T size_in_wchars;
	EVERYTHING3_WCHAR stack_buf[_EVERYTHING3_WCHAR_BUF_STACK_SIZE];
} _everything3_wchar_buf_t;

typedef struct _everything3_utf8_buf_s {
	EVERYTHING3_UTF8 *buf;
	SIZE_T length_in_bytes;
	SIZE_T size_in_bytes;
	EVERYTHING3_UTF8 stack_buf[_EVERYTHING3_UTF8_BUF_STACK_SIZE];
} _everything3_utf8_buf_t;

typedef struct _everything3_message_s {
	DWORD code;
	DWORD size;
} _everything3_message_t;

typedef struct _everything3_client_s {
	CRITICAL_SECTION cs;
	HANDLE pipe_handle;
	HANDLE send_event;
	HANDLE recv_event;
	HANDLE shutdown_event;
	// overlapped structs must remain valid until the pipe is closed.
	OVERLAPPED send_overlapped;
	OVERLAPPED recv_overlapped;
} _everything3_client_t;

static void _everything3_Lock(_everything3_client_t *client);
static void _everything3_Unlock(_everything3_client_t *client);
static void *_everything3_mem_alloc(SIZE_T size);
static void *_everything3_mem_calloc(SIZE_T size);
static void _everything3_mem_free(void *ptr);
static SIZE_T _everything3_safe_size_add(SIZE_T a, SIZE_T b);
static EVERYTHING3_WCHAR *_everything3_wchar_string_cat_wchar_string_no_null_terminate(EVERYTHING3_WCHAR *buf, EVERYTHING3_WCHAR *current_d, const EVERYTHING3_WCHAR *s);
static void _everything3_wchar_buf_init(_everything3_wchar_buf_t *wcbuf);
static void _everything3_wchar_buf_kill(_everything3_wchar_buf_t *wcbuf);
static void _everything3_wchar_buf_empty(_everything3_wchar_buf_t *wcbuf);
static BOOL _everything3_wchar_buf_grow_size(_everything3_wchar_buf_t *wcbuf, SIZE_T length_in_wchars);
static BOOL _everything3_wchar_buf_grow_length(_everything3_wchar_buf_t *wcbuf, SIZE_T length_in_wchars);
static BOOL _everything3_wchar_buf_get_pipe_name(_everything3_wchar_buf_t *wcbuf, const EVERYTHING3_WCHAR *instance_name, BOOL allow_session);
static BOOL _everything3_write_pipe(_everything3_client_t *client, const void *in_data, DWORD in_size);
static BOOL _everything3_send(_everything3_client_t *client, DWORD code, const void *in_data, SIZE_T in_size);
static BOOL _everything3_recv_header(_everything3_client_t *client, _everything3_message_t *recv_header);
static BOOL _everything3_recv_data(_everything3_client_t *client, void *buf, SIZE_T buf_size);
static BOOL _everything3_recv_skip(_everything3_client_t *client, SIZE_T size);
static BOOL _everything3_ioctrl(_everything3_client_t *client, DWORD code, const void *in_data, SIZE_T in_size, void *out_data, SIZE_T out_size, SIZE_T *out_numread);
static void _everything3_utf8_buf_init(_everything3_utf8_buf_t *wcbuf);
static void _everything3_utf8_buf_kill(_everything3_utf8_buf_t *wcbuf);
static void _everything3_utf8_buf_empty(_everything3_utf8_buf_t *wcbuf);
static BOOL _everything3_utf8_buf_grow_size(_everything3_utf8_buf_t *wcbuf, SIZE_T size_in_bytes);
static BOOL _everything3_utf8_buf_grow_length(_everything3_utf8_buf_t *wcbuf, SIZE_T length_in_bytes);
static BOOL _everything3_utf8_buf_copy_wchar_string(_everything3_utf8_buf_t *cbuf, const EVERYTHING3_WCHAR *ws);
static EVERYTHING3_UTF8 *_everything3_utf8_string_copy_wchar_string(EVERYTHING3_UTF8 *buf, const EVERYTHING3_WCHAR *ws);

static EVERYTHING3_WCHAR *_everything3_wchar_string_cat_wchar_string_no_null_terminate(EVERYTHING3_WCHAR *buf, EVERYTHING3_WCHAR *current_d, const EVERYTHING3_WCHAR *s) {
	const EVERYTHING3_WCHAR *p;
	EVERYTHING3_WCHAR *d;

	p = s;
	d = current_d;

	while (*p) {
		if (buf) {
			*d++ = *p;
		} else {
			d = (WCHAR *)_everything3_safe_size_add((SIZE_T)d, 1);
		}

		p++;
	}

	return d;
}

static EVERYTHING3_WCHAR *_everything3_wchar_string_cat_format_dword(EVERYTHING3_WCHAR *buf, EVERYTHING3_WCHAR *current_d, DWORD number) {
	EVERYTHING3_WCHAR num_buf[32];
	EVERYTHING3_WCHAR *num_d;
	DWORD i;

	num_d = num_buf + 32;
	i = number;

	num_d--;
	*num_d = 0;

	if (i) {
loop2:
		num_d--;
		*num_d = '0' + (int)(i % 10);

		i /= 10;

		if (i) {
			goto loop2;
		}
	} else {
		num_d--;
		*num_d = '0';
	}

	return _everything3_wchar_string_cat_wchar_string_no_null_terminate(buf, current_d, num_d);
}

static int _everything3_unicode_hex_char(int value) {
	if ((value >= 0) && (value < 10)) {
		return '0' + value;
	}

	return 'A' + value - 10;
}

static EVERYTHING3_WCHAR *_everything3_cat_escaped_instance_name(EVERYTHING3_WCHAR *buf, EVERYTHING3_WCHAR *dstart, const EVERYTHING3_WCHAR *instance_name) {
	EVERYTHING3_WCHAR *d;
	const EVERYTHING3_WCHAR *p;

	d = dstart;
	p = instance_name;

	while (*p) {
		switch (*p) {
			case '%':
			case ':': // invalid pipe name
			case '\\': // invalid pipe name
				if (buf) {
					*d++ = '%';
					*d++ = _everything3_unicode_hex_char(*p >> 4);
					*d++ = _everything3_unicode_hex_char(*p & 0x0f);
				} else {
					d += 3;
				}
				break;

			default:
				if (buf) {
					*d++ = *p;
				} else {
					d++;
				}
				break;
		}

		p++;
	}

	return d;
}

static EVERYTHING3_WCHAR *_everything3_get_pipe_name(EVERYTHING3_WCHAR *buf, const EVERYTHING3_WCHAR *instance_name, BOOL got_session_id, DWORD session_id) {
	EVERYTHING3_WCHAR *d;

	d = buf;

	d = _everything3_wchar_string_cat_wchar_string_no_null_terminate(buf, d, L"\\\\.\\PIPE\\Everything IPC");

	if (got_session_id) {
		d = _everything3_wchar_string_cat_wchar_string_no_null_terminate(buf, d, L" Session ");
		d = _everything3_wchar_string_cat_format_dword(buf, d, session_id);
	}

	if ((instance_name) && (*instance_name)) {
		d = _everything3_wchar_string_cat_wchar_string_no_null_terminate(buf, d, L" (");
		d = _everything3_cat_escaped_instance_name(buf, d, instance_name);
		d = _everything3_wchar_string_cat_wchar_string_no_null_terminate(buf, d, L")");
	}

	if (buf) {
		*d = 0;
	}

	return d;
}

static BOOL _everything3_wchar_buf_get_pipe_name(_everything3_wchar_buf_t *wcbuf, const EVERYTHING3_WCHAR *instance_name, BOOL allow_session) {
	BOOL got_session_id;
	DWORD session_id;

	got_session_id = FALSE;
	session_id = 0;

	if (allow_session) {
		if (ProcessIdToSessionId(GetCurrentProcessId(), &session_id)) {
			got_session_id = TRUE;
		}
	}

	if (_everything3_wchar_buf_grow_length(wcbuf, (SIZE_T)_everything3_get_pipe_name(NULL, instance_name, got_session_id, session_id))) {
		_everything3_get_pipe_name(wcbuf->buf, instance_name, got_session_id, session_id);

		return TRUE;
	}

	return FALSE;
}

// connects to the named pipe "\\\\.\\PIPE\\Everything IPC"
// instance_name can BE NULL.
// a NULL instance_name or an empty instance_name will connect to the unnamed instance.
// The Everything 1.5a release will use an "1.5a" instance.
_everything3_client_t *EVERYTHING3_API Everything3_ConnectW(const EVERYTHING3_WCHAR *instance_name) {
	_everything3_client_t *ret;
	_everything3_wchar_buf_t pipe_name_wcbuf;
	BOOL did_session_name;

	ret = NULL;
	_everything3_wchar_buf_init(&pipe_name_wcbuf);
	did_session_name = FALSE;

	if (_everything3_wchar_buf_get_pipe_name(&pipe_name_wcbuf, instance_name, TRUE)) {
		HANDLE pipe_handle;
		DWORD tick_start;

		tick_start = GetTickCount();

retry:
		pipe_handle = CreateFileW(pipe_name_wcbuf.buf, GENERIC_READ | GENERIC_WRITE, 0, 0, OPEN_EXISTING, FILE_FLAG_OVERLAPPED, 0);
		if (pipe_handle != INVALID_HANDLE_VALUE) {
			_everything3_client_t *client;

			client = (_everything3_client_t *)_everything3_mem_calloc(sizeof(_everything3_client_t));

			if (client) {
				InitializeCriticalSection(&client->cs);

				client->pipe_handle = pipe_handle;

				pipe_handle = INVALID_HANDLE_VALUE;

				client->shutdown_event = CreateEvent(0, TRUE, FALSE, 0);
				if (client->shutdown_event) {
					client->send_event = CreateEvent(0, TRUE, FALSE, 0);
					if (client->send_event) {
						client->recv_event = CreateEvent(0, TRUE, FALSE, 0);
						if (client->recv_event) {
							ret = client;
							client = NULL;
						} else {
							SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);
						}
					} else {
						SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);
					}
				} else {
					SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);
				}

				if (client) {
					Everything3_DestroyClient(client);
				}
			} else {
				SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);
			}

			if (pipe_handle != INVALID_HANDLE_VALUE) {
				CloseHandle(pipe_handle);
			}
		} else {
			DWORD last_error;

			last_error = GetLastError();

			if (last_error == ERROR_FILE_NOT_FOUND) {
				if (!did_session_name) {
					// try the pipe name without the session.
					// if our session doesn't match, the server will boot us.
					if (_everything3_wchar_buf_get_pipe_name(&pipe_name_wcbuf, instance_name, FALSE)) {
						did_session_name = TRUE;

						goto retry;
					}
				}
			} else if (last_error == ERROR_PIPE_BUSY) {
				DWORD elapsed;

				elapsed = GetTickCount() - tick_start;

				// the server recreates the pipe server immediately, so this shouldn't take long.
				// the large timeout is for worst case scenarios.
				if (elapsed < _EVERYTHING3_CONNECT_BUSY_TIMEOUT) {
					if (WaitNamedPipe(pipe_name_wcbuf.buf, _EVERYTHING3_CONNECT_BUSY_TIMEOUT - elapsed)) {
						goto retry;
					}
				}
			}

			SetLastError(EVERYTHING3_ERROR_IPC_PIPE_NOT_FOUND);
		}
	} else {
		SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);
	}

	_everything3_wchar_buf_kill(&pipe_name_wcbuf);

	return ret;
}

BOOL EVERYTHING3_API Everything3_ShutdownClient(_everything3_client_t *client) {
	if (client) {
		SetEvent(client->shutdown_event);

		return TRUE;
	}

	SetLastError(EVERYTHING3_ERROR_INVALID_PARAMETER);

	return FALSE;
}

BOOL EVERYTHING3_API Everything3_DestroyClient(_everything3_client_t *client) {
	if (client) {
		Everything3_ShutdownClient(client);

		if (client->pipe_handle != INVALID_HANDLE_VALUE) {
			CloseHandle(client->pipe_handle);

			client->pipe_handle = INVALID_HANDLE_VALUE;
		}

		// close events after the pipe handle, which could still be using them in overlapped IO.
		if (client->recv_event) {
			CloseHandle(client->recv_event);
		}

		if (client->send_event) {
			CloseHandle(client->send_event);
		}

		if (client->shutdown_event) {
			CloseHandle(client->shutdown_event);
		}

		DeleteCriticalSection(&client->cs);

		_everything3_mem_free(client);

		return TRUE;
	} else {
		SetLastError(EVERYTHING3_ERROR_INVALID_PARAMETER);

		return FALSE;
	}
}

static void *_everything3_mem_alloc(SIZE_T size) {
	void *p;

	if (size == SIZE_MAX) {
		SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);

		return NULL;
	}

	p = HeapAlloc(GetProcessHeap(), 0, size);

	if (!p) {
		SetLastError(EVERYTHING3_ERROR_OUT_OF_MEMORY);
	}

	return p;
}

static void *_everything3_mem_calloc(SIZE_T size) {
	void *p;

	p = _everything3_mem_alloc(size);
	if (p) {
		ZeroMemory(p, size);
	}

	return p;
}

static void _everything3_mem_free(void *ptr) {
	HeapFree(GetProcessHeap(), 0, ptr);
}

SIZE_T _everything3_safe_size_add(SIZE_T a, SIZE_T b) {
	SIZE_T c;

	c = a + b;

	if (c < a) {
		return SIZE_MAX;
	}

	return c;
}

static void _everything3_Lock(_everything3_client_t *client) {
	EnterCriticalSection(&client->cs);
}

static void _everything3_Unlock(_everything3_client_t *client) {
	LeaveCriticalSection(&client->cs);
}

static void _everything3_wchar_buf_init(_everything3_wchar_buf_t *wcbuf) {
	wcbuf->buf = wcbuf->stack_buf;
	wcbuf->length_in_wchars = 0;
	wcbuf->size_in_wchars = _EVERYTHING3_WCHAR_BUF_STACK_SIZE;
	wcbuf->buf[0] = 0;
}

static void _everything3_wchar_buf_kill(_everything3_wchar_buf_t *wcbuf) {
	if (wcbuf->buf != wcbuf->stack_buf) {
		_everything3_mem_free(wcbuf->buf);
	}
}

static void _everything3_wchar_buf_empty(_everything3_wchar_buf_t *wcbuf) {
	_everything3_wchar_buf_kill(wcbuf);
	_everything3_wchar_buf_init(wcbuf);
}

static BOOL _everything3_wchar_buf_grow_size(_everything3_wchar_buf_t *wcbuf, SIZE_T size_in_wchars) {
	EVERYTHING3_WCHAR *new_buf;

	if (size_in_wchars <= wcbuf->size_in_wchars) {
		return TRUE;
	}

	_everything3_wchar_buf_empty(wcbuf);

	new_buf = (WCHAR *)_everything3_mem_alloc(_everything3_safe_size_add(size_in_wchars, size_in_wchars));

	if (new_buf) {
		wcbuf->buf = new_buf;
		wcbuf->size_in_wchars = size_in_wchars;

		return TRUE;
	}

	return FALSE;
}

static BOOL _everything3_wchar_buf_grow_length(_everything3_wchar_buf_t *wcbuf, SIZE_T length_in_wchars) {
	if (_everything3_wchar_buf_grow_size(wcbuf, _everything3_safe_size_add(length_in_wchars, 1))) {
		wcbuf->length_in_wchars = length_in_wchars;

		return TRUE;
	}

	return FALSE;
}

static BOOL _everything3_write_pipe(_everything3_client_t *client, const void *in_data, DWORD in_size) {
	const BYTE *send_p;
	DWORD send_run;

	send_p = (const BYTE *)in_data;
	send_run = in_size;

	while (send_run) {
		DWORD numwritten;

		ZeroMemory(&client->send_overlapped, sizeof(OVERLAPPED));
		client->send_overlapped.hEvent = client->send_event;
		ResetEvent(client->send_overlapped.hEvent);

		if (WriteFile(client->pipe_handle, send_p, send_run, &numwritten, &client->send_overlapped)) {
			if (numwritten) {
				send_p += numwritten;
				send_run -= numwritten;

				continue;
			} else {
				SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

				return FALSE;
			}
		} else {
			DWORD last_error;

			last_error = GetLastError();

			if ((last_error == ERROR_IO_INCOMPLETE) || (last_error == ERROR_IO_PENDING)) {
				HANDLE wait_handles[2];
				DWORD wait_ret;

				wait_handles[0] = client->shutdown_event;
				wait_handles[1] = client->send_event;

				wait_ret = WaitForMultipleObjects(2, wait_handles, FALSE, INFINITE);

				if (wait_ret == WAIT_OBJECT_0) {
					SetLastError(EVERYTHING3_ERROR_SHUTDOWN);

					// cancel pending IO and wait for it to complete.
					CancelIo(client->pipe_handle);
					GetOverlappedResult(client->pipe_handle, &client->send_overlapped, &numwritten, TRUE);

					return FALSE;
				}

				if (wait_ret != WAIT_OBJECT_0 + 1) {
					SetLastError(EVERYTHING3_ERROR_SERVER);

					CancelIo(client->pipe_handle);
					GetOverlappedResult(client->pipe_handle, &client->send_overlapped, &numwritten, TRUE);

					return FALSE;
				}

				if (GetOverlappedResult(client->pipe_handle, &client->send_overlapped, &numwritten, TRUE)) {
					if (numwritten) {
						send_p += numwritten;
						send_run -= numwritten;

						continue;
					} else {
						SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

						return FALSE;
					}
				} else {
					SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

					return FALSE;
				}
			} else {
				SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

				return FALSE;
			}
		}
	}

	return TRUE;
}

static BOOL _everything3_send(_everything3_client_t *client, DWORD code, const void *in_data, SIZE_T in_size) {
	BOOL ret;

	ret = FALSE;

	if (in_size <= EVERYTHING3_DWORD_MAX) {
		_everything3_message_t send_message;

		send_message.code = code;
		send_message.size = (DWORD)in_size;

		if (_everything3_write_pipe(client, &send_message, sizeof(_everything3_message_t))) {
			if (_everything3_write_pipe(client, in_data, (DWORD)in_size)) {
				ret = TRUE;
			}
		}
	} else {
		SetLastError(EVERYTHING3_ERROR_INVALID_PARAMETER);
	}

	return ret;
}

static BOOL _everything3_recv_header(_everything3_client_t *client, _everything3_message_t *recv_header) {
	BOOL ret;

	ret = FALSE;

	if (_everything3_recv_data(client, recv_header, sizeof(_everything3_message_t))) {
		if ((recv_header->code == _EVERYTHING3_RESPONSE_OK) || (recv_header->code == _EVERYTHING3_RESPONSE_OK_MORE_DATA)) {
			ret = TRUE;
		} else {
			if (_everything3_recv_skip(client, recv_header->size)) {
				if (recv_header->code == _EVERYTHING3_RESPONSE_ERROR_BAD_REQUEST) {
					SetLastError(EVERYTHING3_ERROR_BAD_REQUEST);
				} else if (recv_header->code == _EVERYTHING3_RESPONSE_ERROR_CANCELLED) {
					SetLastError(EVERYTHING3_ERROR_CANCELLED);
				} else if (recv_header->code == _EVERYTHING3_RESPONSE_ERROR_NOT_FOUND) {
					SetLastError(EVERYTHING3_ERROR_PROPERTY_NOT_FOUND);
				} else if (recv_header->code == _EVERYTHING3_RESPONSE_ERROR_OUT_OF_MEMORY) {
					SetLastError(EVERYTHING3_ERROR_SERVER);
				} else if (recv_header->code == _EVERYTHING3_RESPONSE_ERROR_INVALID_COMMAND) {
					SetLastError(EVERYTHING3_ERROR_INVALID_COMMAND);
				} else {
					SetLastError(EVERYTHING3_ERROR_BAD_RESPONSE);
				}
			}
		}
	}

	return ret;
}

static BOOL _everything3_recv_data(_everything3_client_t *client, void *buf, SIZE_T buf_size) {
	BOOL ret;
	DWORD numread;
	BYTE *recv_p;
	SIZE_T recv_run;

	ret = FALSE;

	recv_p = (BYTE *)buf;
	recv_run = buf_size;

	for (;;) {
		DWORD chunk_size;

		if (!recv_run) {
			ret = TRUE;

			break;
		}

		if (recv_run <= 65536) {
			chunk_size = (DWORD)recv_run;
		} else {
			chunk_size = 65536;
		}

		ZeroMemory(&client->recv_overlapped, sizeof(OVERLAPPED));
		client->recv_overlapped.hEvent = client->recv_event;
		ResetEvent(client->recv_overlapped.hEvent);

		if (ReadFile(client->pipe_handle, recv_p, chunk_size, &numread, &client->recv_overlapped)) {
			if (numread) {
				recv_p += numread;
				recv_run -= numread;
			} else {
				SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

				break;
			}
		} else {
			DWORD last_error;

			last_error = GetLastError();

			if ((last_error == ERROR_IO_INCOMPLETE) || (last_error == ERROR_IO_PENDING)) {
				HANDLE wait_handles[2];
				DWORD wait_ret;

				wait_handles[0] = client->shutdown_event;
				wait_handles[1] = client->recv_event;

				wait_ret = WaitForMultipleObjects(2, wait_handles, FALSE, INFINITE);

				if (wait_ret == WAIT_OBJECT_0) {
					SetLastError(EVERYTHING3_ERROR_SHUTDOWN);

					// cancel pending IO and wait for it to complete.
					CancelIo(client->pipe_handle);
					GetOverlappedResult(client->pipe_handle, &client->recv_overlapped, &numread, TRUE);

					break;
				}

				if (wait_ret != WAIT_OBJECT_0 + 1) {
					SetLastError(EVERYTHING3_ERROR_SHUTDOWN);

					CancelIo(client->pipe_handle);
					GetOverlappedResult(client->pipe_handle, &client->recv_overlapped, &numread, TRUE);

					break;
				}

				if (GetOverlappedResult(client->pipe_handle, &client->recv_overlapped, &numread, TRUE)) {
					if (numread) {
						recv_p += numread;
						recv_run -= numread;
					} else {
						SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

						break;
					}
				} else {
					SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

					break;
				}
			} else {
				SetLastError(EVERYTHING3_ERROR_DISCONNECTED);

				break;
			}
		}
	}

	return ret;
}

static BOOL _everything3_recv_skip(_everything3_client_t *client, SIZE_T size) {
	BOOL ret;
	BYTE buf[256];
	SIZE_T run;

	ret = FALSE;
	run = size;

	for (;;) {
		SIZE_T recv_size;

		if (!run) {
			ret = TRUE;
			break;
		}

		recv_size = run;
		if (recv_size > 256) {
			recv_size = 256;
		}

		if (!_everything3_recv_data(client, buf, recv_size)) {
			break;
		}

		run -= recv_size;
	}

	return ret;
}


static BOOL _everything3_ioctrl(_everything3_client_t *client, DWORD code, const void *in_data, SIZE_T in_size, void *out_data, SIZE_T out_size, SIZE_T *out_numread) {
	BOOL ret;

	ret = FALSE;

	if (client) {
		_everything3_Lock(client);

		if (_everything3_send(client, code, in_data, in_size)) {
			_everything3_message_t recv_header;

			if (_everything3_recv_header(client, &recv_header)) {
				if (recv_header.size <= out_size) {
					if (_everything3_recv_data(client, out_data, recv_header.size)) {
						if (out_numread) {
							*out_numread = recv_header.size;
						}

						ret = TRUE;
					}
				} else {
					if (_everything3_recv_skip(client, recv_header.size)) {
						SetLastError(EVERYTHING3_ERROR_INSUFFICIENT_BUFFER);
					}
				}
			}
		}

		_everything3_Unlock(client);
	} else {
		SetLastError(EVERYTHING3_ERROR_INVALID_PARAMETER);
	}

	return ret;
}

static void _everything3_utf8_buf_init(_everything3_utf8_buf_t *cbuf) {
	cbuf->buf = cbuf->stack_buf;
	cbuf->length_in_bytes = 0;
	cbuf->size_in_bytes = _EVERYTHING3_UTF8_BUF_STACK_SIZE;
	cbuf->buf[0] = 0;
}

static void _everything3_utf8_buf_kill(_everything3_utf8_buf_t *cbuf) {
	if (cbuf->buf != cbuf->stack_buf) {
		_everything3_mem_free(cbuf->buf);
	}
}

static void _everything3_utf8_buf_empty(_everything3_utf8_buf_t *cbuf) {
	_everything3_utf8_buf_kill(cbuf);
	_everything3_utf8_buf_init(cbuf);
}

static BOOL _everything3_utf8_buf_grow_size(_everything3_utf8_buf_t *cbuf, SIZE_T size_in_bytes) {
	BYTE *new_buf;

	if (size_in_bytes <= cbuf->size_in_bytes) {
		return TRUE;
	}

	_everything3_utf8_buf_empty(cbuf);

	new_buf = (BYTE *)_everything3_mem_alloc(size_in_bytes);

	if (new_buf) {
		cbuf->buf = new_buf;
		cbuf->size_in_bytes = size_in_bytes;

		return TRUE;
	}

	return FALSE;
}

static BOOL _everything3_utf8_buf_grow_length(_everything3_utf8_buf_t *cbuf, SIZE_T length_in_bytes) {
	if (_everything3_utf8_buf_grow_size(cbuf, _everything3_safe_size_add(length_in_bytes, 1))) {
		cbuf->length_in_bytes = length_in_bytes;

		return TRUE;
	}

	return FALSE;
}

static EVERYTHING3_UTF8 *_everything3_utf8_string_copy_wchar_string(EVERYTHING3_UTF8 *buf, const EVERYTHING3_WCHAR *ws) {
	const EVERYTHING3_WCHAR *p;
	EVERYTHING3_UTF8 *d;
	int c;

	p = ws;
	d = buf;

	while (*p) {
		c = *p++;

		// surrogates
		if ((c >= 0xD800) && (c < 0xDC00)) {
			if ((*p >= 0xDC00) && (*p < 0xE000)) {
				c = 0x10000 + ((c - 0xD800) << 10) + (*p - 0xDC00);

				p++;
			}
		}

		if (c > 0xffff) {
			// 4 bytes
			if (buf) {
				*d++ = ((c >> 18) & 0x07) | 0xF0; // 11110xxx
				*d++ = ((c >> 12) & 0x3f) | 0x80; // 10xxxxxx
				*d++ = ((c >> 6) & 0x3f) | 0x80; // 10xxxxxx
				*d++ = (c & 0x3f) | 0x80; // 10xxxxxx
			} else {
				d = (EVERYTHING3_UTF8 *)_everything3_safe_size_add((SIZE_T)d, 4);
			}
		} else if (c > 0x7ff) {
			// 3 bytes
			if (buf) {
				*d++ = ((c >> 12) & 0x0f) | 0xE0; // 1110xxxx
				*d++ = ((c >> 6) & 0x3f) | 0x80; // 10xxxxxx
				*d++ = (c & 0x3f) | 0x80; // 10xxxxxx
			} else {
				d = (EVERYTHING3_UTF8 *)_everything3_safe_size_add((SIZE_T)d, 3);
			}
		} else if (c > 0x7f) {
			// 2 bytes
			if (buf) {
				*d++ = ((c >> 6) & 0x1f) | 0xC0; // 110xxxxx
				*d++ = (c & 0x3f) | 0x80; // 10xxxxxx
			} else {
				d = (EVERYTHING3_UTF8 *)_everything3_safe_size_add((SIZE_T)d, 2);
			}
		} else {
			// ascii
			if (buf) {
				*d++ = c;
			} else {
				d = (EVERYTHING3_UTF8 *)_everything3_safe_size_add((SIZE_T)d, 1);
			}
		}
	}

	if (buf) {
		*d = 0;
	}

	return d;
}

static BOOL _everything3_utf8_buf_copy_wchar_string(_everything3_utf8_buf_t *cbuf, const EVERYTHING3_WCHAR *ws) {
	if (ws) {
		if (_everything3_utf8_buf_grow_length(cbuf, (SIZE_T)_everything3_utf8_string_copy_wchar_string(NULL, ws))) {
			_everything3_utf8_string_copy_wchar_string(cbuf->buf, ws);

			return TRUE;
		}
	} else {
		SetLastError(EVERYTHING3_ERROR_INVALID_PARAMETER);
	}

	return FALSE;
}


static EVERYTHING3_UINT64 _everything3_get_folder_size(EVERYTHING3_CLIENT *client, const EVERYTHING3_UTF8 *filename, SIZE_T filename_length_in_bytes) {
	EVERYTHING3_UINT64 ret;
	EVERYTHING3_UINT64 value;
	SIZE_T numread;

	ret = EVERYTHING3_UINT64_MAX;

	if (_everything3_ioctrl(client, _EVERYTHING3_COMMAND_GET_FOLDER_SIZE, filename, filename_length_in_bytes, &value, sizeof(EVERYTHING3_UINT64), &numread)) {
		if (numread == sizeof(EVERYTHING3_UINT64)) {
			ret = value;

			if (ret == EVERYTHING3_UINT64_MAX) {
				SetLastError(EVERYTHING3_OK);
			}
		} else {
			SetLastError(EVERYTHING3_ERROR_BAD_RESPONSE);
		}
	}

	return ret;
}

EVERYTHING3_UINT64 EVERYTHING3_API Everything3_GetFolderSizeFromFilenameW(EVERYTHING3_CLIENT *client, LPCWSTR lpFilename) {
	EVERYTHING3_UINT64 ret;
	_everything3_utf8_buf_t filename_cbuf;

	ret = EVERYTHING3_UINT64_MAX;

	_everything3_utf8_buf_init(&filename_cbuf);

	if (_everything3_utf8_buf_copy_wchar_string(&filename_cbuf, lpFilename)) {
		ret = _everything3_get_folder_size(client, filename_cbuf.buf, filename_cbuf.length_in_bytes);
	}

	_everything3_utf8_buf_kill(&filename_cbuf);

	return ret;
}

// Severely reduced Everything_IPC.h, Copyright (C) 2022 David Carpenter
// https://www.voidtools.com/Everything-SDK.zip

#define EVERYTHING_IPC_WNDCLASSW				L"EVERYTHING_TASKBAR_NOTIFICATION"
#define EVERYTHING_IPC_WNDCLASSW_15A			L"EVERYTHING_TASKBAR_NOTIFICATION_(1.5a)"

#define EVERYTHING_IPC_MATCHCASE				0x00000001
#define EVERYTHING_IPC_MATCHDIACRITICS			0x00000010
#define EVERYTHING_IPC_COPYDATA_QUERY2W			18
#define EVERYTHING_IPC_SORT_NAME_ASCENDING		1

#define EVERYTHING_IPC_QUERY2_REQUEST_SIZE		0x00000010

typedef struct {
	DWORD reply_hwnd;
	DWORD reply_copydata_message;
	DWORD search_flags;
	DWORD offset;
	DWORD max_results;
	DWORD request_flags;
	DWORD sort_type;
} EVERYTHING_IPC_QUERY2;

typedef struct {
	DWORD totitems;
	DWORD numitems;
	DWORD offset;
	DWORD request_flags;
	DWORD sort_type;
} EVERYTHING_IPC_LIST2;

typedef struct {
	DWORD flags;
	DWORD data_offset;
} EVERYTHING_IPC_ITEM2;

// clang-format on
#pragma endregion  // everything_sdk

constexpr DWORD kGsTimeoutIPC = 1000;

#define GS_SEARCH_PREFIX L"folder:wfn:\""
#define GS_SEARCH_SUFFIX L"\""

std::atomic<HWND> g_gsReceiverWnd;

struct {
    // Auto-reset event signalled when a reply to a search query is received.
    std::atomic<HANDLE> hEvent;
    DWORD dwID;
    bool bResult;
    int64_t liSize;
} g_gsReply;

std::mutex g_gsReplyMutex;
std::mutex g_gsReplyCopyDataMutex;
std::atomic<DWORD> g_gsReplyCounter;

enum : unsigned {
    ES_QUERY_OK,
    ES_QUERY_NO_INDEX,
    ES_QUERY_NO_ES_IPC,
    ES_QUERY_NO_PLUGIN_IPC,
    ES_QUERY_TIMEOUT,
    ES_QUERY_REPLY_TIMEOUT,
    ES_QUERY_ZERO_SIZE_REPARSE_POINT,
};

PCWSTR g_gsQueryStatus[] = {
    L"Ok",
    L"No Index",
    L"No ES IPC",
    L"No Plugin IPC",
    L"Query Timeout",
    L"Reply Timeout",
    L"Zero-size reparse point",
};

std::mutex g_everything4Wh_ThreadMutex;
std::atomic<HANDLE> g_everything4Wh_Thread;
HANDLE g_everything4Wh_ThreadReadyEvent;

bool IsNetworkPath(PCWSTR folderPath) {
    // UNC path, e.g. \\server\share.
    if (folderPath[0] == L'\\' && folderPath[1] == L'\\') {
        return true;
    }

    // Mapped network drive, e.g. Z:\. GetDriveType reads the drive type from
    // the local mount table without hitting the network, so it's cheap.
    if (((folderPath[0] >= L'A' && folderPath[0] <= L'Z') ||
         (folderPath[0] >= L'a' && folderPath[0] <= L'z')) &&
        folderPath[1] == L':' && folderPath[2] == L'\\') {
        WCHAR root[] = {folderPath[0], L':', L'\\', L'\0'};
        if (GetDriveType(root) == DRIVE_REMOTE) {
            return true;
        }
    }

    return false;
}

bool IsReparse(PCWSTR folderPath) {
    WIN32_FILE_ATTRIBUTE_DATA fad = {};
    return GetFileAttributesEx(folderPath, GetFileExInfoStandard, &fad) &&
           (fad.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT);
}

// Code based on:
// https://github.com/transmission/transmission/blob/f2aeb11b0733957d8d77d7038daa3ae88442dd5b/libtransmission/file-win32.cc
std::wstring NativePathToPath(std::wstring_view wide_path) {
    constexpr auto NativeUncPathPrefix = L"\\\\?\\UNC\\"sv;
    if (wide_path.starts_with(NativeUncPathPrefix)) {
        wide_path.remove_prefix(std::size(NativeUncPathPrefix));
        std::wstring result{L"\\\\"};
        result += wide_path;
        return result;
    }

    constexpr auto NativeLocalPathPrefix = L"\\\\?\\"sv;
    if (wide_path.starts_with(NativeLocalPathPrefix)) {
        wide_path.remove_prefix(std::size(NativeLocalPathPrefix));
        return std::wstring{wide_path};
    }

    return std::wstring{wide_path};
}

// Code based on:
// https://github.com/transmission/transmission/blob/f2aeb11b0733957d8d77d7038daa3ae88442dd5b/libtransmission/file-win32.cc
std::wstring ResolvePath(PCWSTR path) {
    std::wstring result;

    if (auto const handle = CreateFile(
            path, FILE_READ_EA,
            FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr,
            OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS, nullptr);
        handle != INVALID_HANDLE_VALUE) {
        if (auto const wide_ret_size =
                GetFinalPathNameByHandle(handle, nullptr, 0, 0);
            wide_ret_size != 0) {
            std::wstring wide_ret;
            wide_ret.resize(wide_ret_size);
            if (GetFinalPathNameByHandle(handle, std::data(wide_ret),
                                         wide_ret_size,
                                         0) == wide_ret_size - 1) {
                // `wide_ret_size` includes the terminating '\0'; remove it from
                // `wide_ret`.
                wide_ret.resize(std::size(wide_ret) - 1);
                result = NativePathToPath(wide_ret);
            }
        }

        CloseHandle(handle);
    }

    return result;
}

// Returns the target of a symbolic link or a junction if it's a network
// location, or an empty string otherwise. Only the link itself is read, its
// target isn't accessed.
std::wstring GetReparsePointNetworkTarget(PCWSTR folderPath) {
    HANDLE handle = CreateFile(
        folderPath, FILE_READ_ATTRIBUTES,
        FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr,
        OPEN_EXISTING, FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT,
        nullptr);
    if (handle == INVALID_HANDLE_VALUE) {
        return {};
    }

    // Layout of REPARSE_DATA_BUFFER from the DDK, up to the path buffer.
    struct ReparseData {
        ULONG ReparseTag;
        USHORT ReparseDataLength;
        USHORT Reserved;
        USHORT SubstituteNameOffset;
        USHORT SubstituteNameLength;
        USHORT PrintNameOffset;
        USHORT PrintNameLength;
    };

    std::vector<BYTE> buffer(MAXIMUM_REPARSE_DATA_BUFFER_SIZE);
    DWORD bytesReturned;
    BOOL succeeded =
        DeviceIoControl(handle, FSCTL_GET_REPARSE_POINT, nullptr, 0,
                        buffer.data(), buffer.size(), &bytesReturned, nullptr);
    CloseHandle(handle);
    if (!succeeded || bytesReturned < sizeof(ReparseData)) {
        return {};
    }

    const auto* reparseData = (const ReparseData*)buffer.data();

    // Symbolic links have an additional Flags field before the path buffer.
    size_t pathBufferOffset;
    switch (reparseData->ReparseTag) {
        case IO_REPARSE_TAG_SYMLINK:
            pathBufferOffset = sizeof(ReparseData) + sizeof(ULONG);
            break;
        case IO_REPARSE_TAG_MOUNT_POINT:
            pathBufferOffset = sizeof(ReparseData);
            break;
        default:
            return {};
    }

    size_t offset = pathBufferOffset + reparseData->SubstituteNameOffset;
    size_t length = reparseData->SubstituteNameLength;
    if (offset + length > bytesReturned) {
        return {};
    }

    std::wstring_view target((PCWSTR)(buffer.data() + offset),
                             length / sizeof(WCHAR));

    // Absolute targets, e.g. \??\UNC\server\share or \??\Z:\folder. Relative
    // symbolic links don't have this prefix.
    constexpr auto kNtPathPrefix = L"\\??\\"sv;
    if (!target.starts_with(kNtPathPrefix)) {
        return {};
    }

    // The \??\ NT prefix is equivalent to the \\?\ Win32 prefix.
    target.remove_prefix(kNtPathPrefix.size());
    std::wstring path = NativePathToPath(L"\\\\?\\" + std::wstring(target));
    if (!IsNetworkPath(path.c_str())) {
        return {};
    }

    return path;
}

DWORD WINAPI Everything4Wh_Thread(void* parameter);

// If checkReparsePoint is set, a zero size is checked for being a reparse
// point, which accesses the folder.
unsigned Everything4Wh_GetFileSize(PCWSTR folderPath,
                                   int64_t* size,
                                   bool checkReparsePoint = true) {
    *size = 0;

    // Prevent querying from within the Everything process to avoid deadlocks.
    if (g_isEverything) {
        return ES_QUERY_NO_ES_IPC;
    }

    EVERYTHING3_CLIENT* pClient = Everything3_ConnectW(nullptr);
    if (pClient) {
        Wh_Log(L"Connected to Everything IPC (unnamed instance)");
    } else {
        pClient = Everything3_ConnectW(L"1.5a");
        if (pClient) {
            Wh_Log(L"Connected to Everything IPC (v1.5a)");
        }
    }

    if (pClient) {
        *size = Everything3_GetFolderSizeFromFilenameW(pClient, folderPath);
        Everything3_DestroyClient(pClient);

        if (*size == -1) {
            return ES_QUERY_NO_INDEX;
        }

        if (!*size && checkReparsePoint && IsReparse(folderPath)) {
            return ES_QUERY_ZERO_SIZE_REPARSE_POINT;
        }

        return ES_QUERY_OK;
    }

    HWND hEverything = FindWindow(EVERYTHING_IPC_WNDCLASSW_15A, nullptr);
    if (hEverything) {
        Wh_Log(L"Found Everything IPC window (v1.5a) 0x%08X",
               (DWORD)(DWORD_PTR)hEverything);
    } else {
        hEverything = FindWindow(EVERYTHING_IPC_WNDCLASSW, nullptr);
        if (hEverything) {
            Wh_Log(L"Found Everything IPC window 0x%08X",
                   (DWORD)(DWORD_PTR)hEverything);
        }
    }

    if (!hEverything) {
        return ES_QUERY_NO_ES_IPC;
    }

    if (!g_everything4Wh_Thread) {
        std::lock_guard<std::mutex> guard(g_everything4Wh_ThreadMutex);

        if (!g_everything4Wh_Thread) {
            g_everything4Wh_ThreadReadyEvent =
                CreateEvent(nullptr, TRUE, FALSE, nullptr);

            g_everything4Wh_Thread = CreateThread(
                nullptr, 0, Everything4Wh_Thread, nullptr, 0, nullptr);
            if (g_everything4Wh_Thread) {
                // Wait for a message queue to be created.
                WaitForSingleObject(g_everything4Wh_ThreadReadyEvent, INFINITE);
                CloseHandle(g_everything4Wh_ThreadReadyEvent);
            } else {
                Wh_Log(L"CreateThread failed: %d", GetLastError());
            }

            g_everything4Wh_ThreadReadyEvent = nullptr;
        }
    }

    HWND hReceiverWnd = g_gsReceiverWnd;

    if (!hReceiverWnd) {
        return ES_QUERY_NO_PLUGIN_IPC;
    }

    DWORD dwSize = sizeof(EVERYTHING_IPC_QUERY2) +
                   sizeof(GS_SEARCH_PREFIX GS_SEARCH_SUFFIX) +
                   (wcslen(folderPath) * sizeof(WCHAR));
    std::vector<BYTE> queryBuffer(dwSize, 0);
    EVERYTHING_IPC_QUERY2* pQuery = (EVERYTHING_IPC_QUERY2*)queryBuffer.data();

    pQuery->reply_hwnd = (DWORD)(DWORD_PTR)hReceiverWnd;
    pQuery->reply_copydata_message = ++g_gsReplyCounter;
    // Pokémon != Pokemon | folder != FOLDER (Windows Subsystem for Linux).
    pQuery->search_flags =
        EVERYTHING_IPC_MATCHCASE | EVERYTHING_IPC_MATCHDIACRITICS;
    pQuery->offset = 0;
    pQuery->max_results = 1;
    pQuery->request_flags = EVERYTHING_IPC_QUERY2_REQUEST_SIZE;
    // Unused (defined for clarity).
    pQuery->sort_type = EVERYTHING_IPC_SORT_NAME_ASCENDING;

    swprintf_s((LPWSTR)(pQuery + 1),
               (dwSize - sizeof(*pQuery)) / sizeof(wchar_t), L"%s%s%s",
               GS_SEARCH_PREFIX, folderPath, GS_SEARCH_SUFFIX);

    COPYDATASTRUCT cds = {
        .dwData = EVERYTHING_IPC_COPYDATA_QUERY2W,
        .cbData = dwSize,
        .lpData = pQuery,
    };

    std::lock_guard<std::mutex> guard(g_gsReplyMutex);

    {
        std::lock_guard<std::mutex> copyDataGuard(g_gsReplyCopyDataMutex);
        g_gsReply.dwID = pQuery->reply_copydata_message;
    }

    unsigned result;

    ResetEvent(g_gsReply.hEvent);

    LRESULT lrPending = SendMessageTimeout(
        hEverything, WM_COPYDATA, (WPARAM)hReceiverWnd, (LPARAM)&cds,
        SMTO_BLOCK | SMTO_ABORTIFHUNG, kGsTimeoutIPC, nullptr);
    if (lrPending) {
        // Wait on ReceiverWndProc (below) to signal that the reply was
        // processed.
        DWORD waitResult = WaitForSingleObject(g_gsReply.hEvent, kGsTimeoutIPC);
        if (waitResult != WAIT_OBJECT_0) {
            result = ES_QUERY_REPLY_TIMEOUT;
        } else if (!g_gsReply.bResult) {
            result = ES_QUERY_NO_INDEX;
        } else if (!g_gsReply.liSize && checkReparsePoint &&
                   IsReparse(folderPath)) {
            result = ES_QUERY_ZERO_SIZE_REPARSE_POINT;
        } else {
            *size = g_gsReply.liSize;
            result = ES_QUERY_OK;
        }
    } else {
        result = ES_QUERY_TIMEOUT;
    }

    {
        std::lock_guard<std::mutex> copyDataGuard(g_gsReplyCopyDataMutex);
        g_gsReply.dwID = 0;
    }

    return result;
}

LRESULT CALLBACK Everything4Wh_ReceiverWndProc(HWND hWnd,
                                               UINT uMsg,
                                               WPARAM wParam,
                                               LPARAM lParam) {
    switch (uMsg) {
        case WM_COPYDATA: {
            std::lock_guard<std::mutex> guard(g_gsReplyCopyDataMutex);

            COPYDATASTRUCT* pcds = (COPYDATASTRUCT*)lParam;

            if (pcds->dwData == g_gsReply.dwID) {
                EVERYTHING_IPC_LIST2* list =
                    (EVERYTHING_IPC_LIST2*)pcds->lpData;

                if (list->numitems) {
                    g_gsReply.liSize =
                        *(int64_t*)(((BYTE*)(list + 1)) +
                                    sizeof(EVERYTHING_IPC_ITEM2));
                    g_gsReply.bResult = true;
                } else {
                    g_gsReply.liSize = 0;
                    g_gsReply.bResult = false;
                }

                SetEvent(g_gsReply.hEvent);
            }

            return TRUE;
        }
    }

    return DefWindowProc(hWnd, uMsg, wParam, lParam);
}

HMODULE GetCurrentModuleHandle() {
    HMODULE module;
    if (!GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                               GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                           L"", &module)) {
        return nullptr;
    }

    return module;
}

DWORD WINAPI Everything4Wh_Thread(void* parameter) {
    constexpr WCHAR kClassName[] = "WindhawkEverythingReceiver_" WH_MOD_ID;

    HANDLE hEvent = CreateEvent(nullptr, TRUE, FALSE, nullptr);
    if (!hEvent) {
        Wh_Log(L"CreateEvent failed");
        return 1;
    }

    WNDCLASSEXW wc = {
        .cbSize = sizeof(WNDCLASSEXW),
        .lpfnWndProc = Everything4Wh_ReceiverWndProc,
        .hInstance = GetCurrentModuleHandle(),
        .lpszClassName = kClassName,
    };

    if (!RegisterClassEx(&wc)) {
        Wh_Log(L"RegisterClassEx failed");
        CloseHandle(hEvent);
        return 1;
    }

    HWND hReceiverWnd =
        CreateWindowEx(0, wc.lpszClassName, nullptr, 0, 0, 0, 0, 0,
                       HWND_MESSAGE, nullptr, wc.hInstance, nullptr);
    if (!hReceiverWnd) {
        Wh_Log(L"CreateWindowEx failed");
        UnregisterClass(wc.lpszClassName, wc.hInstance);
        CloseHandle(hEvent);
        return 1;
    }

    ChangeWindowMessageFilterEx(hReceiverWnd, WM_COPYDATA, MSGFLT_ALLOW,
                                nullptr);

    g_gsReply.hEvent = hEvent;
    g_gsReceiverWnd = hReceiverWnd;

    Wh_Log(L"hReceiverWnd=0x%08X", (DWORD)(DWORD_PTR)hReceiverWnd);

    SetEvent(g_everything4Wh_ThreadReadyEvent);

    BOOL bRet;
    MSG msg;
    while ((bRet = GetMessage(&msg, nullptr, 0, 0)) != 0) {
        if (bRet == -1) {
            msg.wParam = 0;
            break;
        }

        if (msg.hwnd == nullptr && msg.message == WM_APP) {
            g_gsReceiverWnd = nullptr;
            DestroyWindow(hReceiverWnd);
            PostQuitMessage(0);
            continue;
        }

        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    UnregisterClass(wc.lpszClassName, wc.hInstance);
    g_gsReply.hEvent = nullptr;
    CloseHandle(hEvent);
    return 0;
}

std::vector<BYTE> PIDLToVector(const ITEMIDLIST* pidl) {
    if (!pidl) {
        return {};
    }

    const BYTE* ptr = reinterpret_cast<const BYTE*>(pidl);
    size_t size = ILGetSize(pidl);
    return std::vector<BYTE>(ptr, ptr + size);
}

std::vector<BYTE> GetVectorFromIShellFolder(IShellFolder2* shellFolder) {
    LPITEMIDLIST pidl;
    HRESULT hr = SHGetIDListFromObject(shellFolder, &pidl);
    if (FAILED(hr)) {
        return {};
    }

    std::vector<BYTE> pidlVector = PIDLToVector(pidl);
    CoTaskMemFree(pidl);
    return pidlVector;
}

thread_local std::vector<BYTE> g_cacheShellFolder;
thread_local std::map<std::vector<BYTE>, std::optional<ULONGLONG>>
    g_cacheShellFolderSizes;
thread_local DWORD g_cacheShellFolderLastUsedTickCount;

constexpr GUID KStorage = {0xB725F130,
                           0x47EF,
                           0x101A,
                           {0xA5, 0xF1, 0x02, 0x60, 0x8C, 0x9E, 0xEB, 0xAC}};
constexpr PROPERTYKEY kPKEY_Size = {KStorage, 12};

class SizeCalculator : public INamespaceWalkCB2 {
   public:
    SizeCalculator() : m_totalSize(0) {}
    virtual ~SizeCalculator() {}

    // IUnknown methods
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid,
                                             void** ppvObject) override {
        winrt::guid riidguid{riid};
        if (riidguid == winrt::guid_of<IUnknown>() ||
            riidguid == winrt::guid_of<INamespaceWalkCB>() ||
            riidguid == winrt::guid_of<INamespaceWalkCB2>()) {
            *ppvObject = static_cast<INamespaceWalkCB2*>(this);
            AddRef();
            return S_OK;
        }
        *ppvObject = nullptr;
        return E_NOINTERFACE;
    }

    ULONG STDMETHODCALLTYPE AddRef() override {
        return InterlockedIncrement(&m_refCount);
    }

    ULONG STDMETHODCALLTYPE Release() override {
        ULONG count = InterlockedDecrement(&m_refCount);
        if (count == 0) {
            delete this;
        }
        return count;
    }

    // INamespaceWalkCB methods
    HRESULT STDMETHODCALLTYPE FoundItem(IShellFolder* psf,
                                        LPCITEMIDLIST pidl) override {
        winrt::com_ptr<IShellFolder2> psf2;
        HRESULT hr = psf->QueryInterface(IID_PPV_ARGS(psf2.put()));
        if (FAILED(hr)) {
            Wh_Log(L"Failed: %08X", hr);
            return hr;
        }

        VARIANT varSize;
        hr = psf2->GetDetailsEx(pidl, &kPKEY_Size, &varSize);
        if (SUCCEEDED(hr) && varSize.vt == VT_UI8) {
            m_totalSize += varSize.ullVal;
        }

        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE EnterFolder(IShellFolder* /*psf*/,
                                          LPCITEMIDLIST /*pidl*/) override {
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE LeaveFolder(IShellFolder* /*psf*/,
                                          LPCITEMIDLIST /*pidl*/) override {
        return S_OK;
    }

    HRESULT STDMETHODCALLTYPE WalkComplete(HRESULT hr) override { return S_OK; }

    HRESULT STDMETHODCALLTYPE
    InitializeProgressDialog(LPWSTR* /*ppszTitle*/,
                             LPWSTR* /*ppszCancel*/) override {
        return E_NOTIMPL;
    }

    // Get the total size.
    ULONGLONG GetTotalSize() const { return m_totalSize; }

   private:
    ULONG m_refCount = 1;
    ULONGLONG m_totalSize;
};

std::optional<ULONGLONG> CalculateFolderSize(IShellFolder2* shellFolder) {
    // Create the namespace walker.
    winrt::com_ptr<INamespaceWalk> namespaceWalk;
    HRESULT hr = CoCreateInstance(CLSID_NamespaceWalker, nullptr, CLSCTX_INPROC,
                                  IID_PPV_ARGS(namespaceWalk.put()));
    if (FAILED(hr)) {
        Wh_Log(L"Failed: %08X", hr);
        return std::nullopt;
    }

    // Create the callback object.
    SizeCalculator* callback = new SizeCalculator();

    // Enumerate child items and sum sizes in the callback.
    hr = namespaceWalk->Walk(
        shellFolder, NSWF_DONT_ACCUMULATE_RESULT | NSWF_DONT_TRAVERSE_LINKS,
        255, callback);
    if (FAILED(hr)) {
        Wh_Log(L"Failed: %08X", hr);
        callback->Release();
        return std::nullopt;
    }

    ULONGLONG totalSize = callback->GetTotalSize();
    callback->Release();

    return totalSize;
}

std::wstring GetFolderPathFromIShellFolder(IShellFolder2* shellFolder) {
    LPITEMIDLIST pidl;
    HRESULT hr = SHGetIDListFromObject(shellFolder, &pidl);
    if (FAILED(hr)) {
        return {};
    }

    std::wstring path;
    path.resize(MAX_PATH);
    while (
        !SHGetPathFromIDListEx(pidl, &path[0], path.size(), GPFIDL_DEFAULT)) {
        // The maximum path length is documented to be "approximately" 32,767.
        if (path.size() >= 32767 + 256) {
            CoTaskMemFree(pidl);
            return {};
        }

        path.resize(path.size() * 2);
    }

    path.resize(wcslen(path.c_str()));
    CoTaskMemFree(pidl);

    // SHGetPathFromIDListEx() for long path returns path with super path prefix
    // "\\\\?\\".
    constexpr auto kSuperPathPrefix = L"\\\\?\\"sv;
    if (path.starts_with(kSuperPathPrefix)) {
        path = path.substr(kSuperPathPrefix.size());
    }

    return path;
}

#pragma region on_click

// The "calculate on click" option. Folders with no calculated size get a
// special size value, which is shown as an icon when formatted for display.
// Clicking the size cell of a folder calculates its size in a background
// thread, and the item is refreshed periodically to show the progress.
namespace OnClick {

// Special values returned to the items view instead of a real size. Real sizes
// never reach 2^63, so these values can't be confused with real sizes.
constexpr ULONGLONG kNotCalculated = 0xFFFFFFFFFFFFFFFEull;
// In progress: bit 63 set, bits 58-62 clear, bits 56-57 hold the spinner frame
// and bits 0-55 hold the size calculated so far.
constexpr ULONGLONG kProgressFlag = 1ull << 63;
constexpr int kProgressFrameShift = 56;
constexpr ULONGLONG kProgressSizeMask = (1ull << kProgressFrameShift) - 1;
constexpr ULONGLONG kProgressReservedMask = 0x1Full << 58;

constexpr WCHAR kSpinnerFrames[] = L"◐◓◑◒";
constexpr DWORD kRefreshIntervalMs = 250;

bool IsProgressValue(ULONGLONG value) {
    return (value & kProgressFlag) && !(value & kProgressReservedMask);
}

bool IsSpecialValue(ULONGLONG value) {
    return value == kNotCalculated || IsProgressValue(value);
}

ULONGLONG MakeProgressValue(ULONGLONG size, unsigned frame) {
    return kProgressFlag | ((ULONGLONG)(frame % 4) << kProgressFrameShift) |
           std::min(size, kProgressSizeMask);
}

bool IsSpecialSizeVariant(const PROPERTYKEY& key, const PROPVARIANT& propvar) {
    return g_settings.calculateFolderSizes == CalculateFolderSizes::onClick &&
           IsEqualPropertyKey(key, kPKEY_Size) && propvar.vt == VT_UI8 &&
           IsSpecialValue(propvar.uhVal.QuadPart);
}

// Builds the display text of a special value. formatSize formats a regular
// size, and is used for the size calculated so far.
template <typename FormatSize>
std::wstring FormatSpecialValue(ULONGLONG value, FormatSize formatSize) {
    if (value == kNotCalculated) {
        return g_settings.onClickIcon;
    }

    std::wstring text(1, kSpinnerFrames[(value >> kProgressFrameShift) & 3]);
    text += L' ';
    text += formatSize(value & kProgressSizeMask);
    return text;
}

struct Entry {
    std::atomic<ULONGLONG> size{0};
    std::atomic<unsigned> frame{0};
    std::atomic<bool> done{false};
};

std::mutex g_entriesMutex;
std::unordered_map<std::wstring, std::shared_ptr<Entry>> g_entries;

std::mutex g_threadsMutex;
std::vector<HANDLE> g_calculationThreads;
std::atomic<bool> g_stopping;

std::wstring NormalizePath(std::wstring_view path) {
    std::wstring result(path);
    while (result.size() > 3 && result.back() == L'\\') {
        result.pop_back();
    }

    CharLowerBuffW(result.data(), (DWORD)result.size());
    return result;
}

bool IsFileSystemPath(std::wstring_view path) {
    return (path.size() >= 3 && path[1] == L':' && path[2] == L'\\') ||
           path.starts_with(L"\\\\");
}

std::wstring ToLongPath(const std::wstring& path) {
    if (path.starts_with(L"\\\\?\\")) {
        return path;
    }

    if (path.starts_with(L"\\\\")) {
        return L"\\\\?\\UNC\\" + path.substr(2);
    }

    return L"\\\\?\\" + path;
}

void NotifyItemChanged(const std::wstring& path) {
    SHChangeNotify(SHCNE_UPDATEITEM, SHCNF_PATHW | SHCNF_FLUSHNOWAIT,
                   path.c_str(), nullptr);
}

// The value to report for a folder, or nullopt to report no size. Special
// values are only reported to the items view, other callers (sorting,
// infotips, the status bar) only get final sizes.
std::optional<ULONGLONG> GetValue(const std::wstring& path,
                                  bool forItemsView) {
    std::shared_ptr<Entry> entry;
    {
        std::lock_guard lock(g_entriesMutex);
        auto it = g_entries.find(NormalizePath(path));
        if (it != g_entries.end()) {
            entry = it->second;
        }
    }

    if (!entry) {
        return forItemsView ? std::optional(kNotCalculated) : std::nullopt;
    }

    if (entry->done) {
        return entry->size.load();
    }

    if (!forItemsView) {
        return std::nullopt;
    }

    return MakeProgressValue(entry->size, entry->frame);
}

HRESULT GetSize(void* pCFSFolder,
                const ITEMID_CHILD* itemidChild,
                PROPVARIANT* propVariant) {
    winrt::com_ptr<IShellFolder2> shellFolder2;
    HRESULT hr =
        ((IUnknown*)pCFSFolder)
            ->QueryInterface(IID_IShellFolder2, shellFolder2.put_void());
    if (FAILED(hr) || !shellFolder2) {
        return S_OK;
    }

    STRRET strret;
    hr = shellFolder2->GetDisplayNameOf(itemidChild, SHGDN_FORPARSING, &strret);
    if (FAILED(hr)) {
        return S_OK;
    }

    if (strret.uType != STRRET_WSTR) {
        return S_OK;
    }

    std::wstring path = strret.pOleStr;
    CoTaskMemFree(strret.pOleStr);

    if (!IsFileSystemPath(path)) {
        return S_OK;
    }

    auto value = GetValue(path, g_inCDefCollection_Item_GetValue_Size);
    if (value) {
        propVariant->uhVal.QuadPart = *value;
        propVariant->vt = VT_UI8;
    }

    return S_OK;
}

struct CalculationParams {
    std::wstring path;
    std::shared_ptr<Entry> entry;
};

DWORD WINAPI CalculationThreadProc(LPVOID parameter) {
    std::unique_ptr<CalculationParams> params(
        static_cast<CalculationParams*>(parameter));
    Entry& entry = *params->entry;

    ULONGLONG total = 0;
    ULONGLONG lastRefresh = GetTickCount64();

    auto refreshIfNeeded = [&]() {
        ULONGLONG now = GetTickCount64();
        if (now - lastRefresh >= kRefreshIntervalMs) {
            entry.size = total;
            entry.frame++;
            NotifyItemChanged(params->path);
            lastRefresh = now;
        }
    };

    std::vector<std::wstring> folders{ToLongPath(params->path)};
    WIN32_FIND_DATAW findData;

    while (!folders.empty() && !g_stopping) {
        std::wstring folder = std::move(folders.back());
        folders.pop_back();

        if (folder.back() != L'\\') {
            folder += L'\\';
        }

        HANDLE findHandle = FindFirstFileExW(
            (folder + L'*').c_str(), FindExInfoBasic, &findData,
            FindExSearchNameMatch, nullptr, FIND_FIRST_EX_LARGE_FETCH);
        if (findHandle == INVALID_HANDLE_VALUE) {
            continue;
        }

        do {
            if (findData.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) {
                // Skip "." and "..", and don't follow junctions and symbolic
                // links, similarly to the "calculated manually" option.
                if (wcscmp(findData.cFileName, L".") != 0 &&
                    wcscmp(findData.cFileName, L"..") != 0 &&
                    !(findData.dwFileAttributes &
                      FILE_ATTRIBUTE_REPARSE_POINT)) {
                    folders.push_back(folder + findData.cFileName);
                }
            } else {
                total += ((ULONGLONG)findData.nFileSizeHigh << 32) |
                         findData.nFileSizeLow;
            }

            refreshIfNeeded();
        } while (!g_stopping && FindNextFileW(findHandle, &findData));

        FindClose(findHandle);
    }

    if (g_stopping) {
        return 0;
    }

    entry.size = total;
    entry.done = true;
    NotifyItemChanged(params->path);

    Wh_Log(L"Calculated %s: %I64u", params->path.c_str(), total);

    return 0;
}

void StartCalculation(const std::wstring& path) {
    std::wstring key = NormalizePath(path);
    auto entry = std::make_shared<Entry>();

    {
        std::lock_guard lock(g_entriesMutex);
        auto [it, inserted] = g_entries.try_emplace(key, entry);
        if (!inserted) {
            if (!it->second->done) {
                // Already in progress.
                return;
            }

            // Already calculated, calculate again to refresh the size.
            it->second = entry;
        }
    }

    Wh_Log(L"Calculating %s", path.c_str());

    auto* params = new CalculationParams{path, entry};
    HANDLE thread =
        CreateThread(nullptr, 0, CalculationThreadProc, params, 0, nullptr);
    if (!thread) {
        delete params;
        std::lock_guard lock(g_entriesMutex);
        auto it = g_entries.find(key);
        if (it != g_entries.end() && it->second == entry) {
            g_entries.erase(it);
        }
        return;
    }

    {
        std::lock_guard lock(g_threadsMutex);
        // Clean up threads which already finished.
        std::erase_if(g_calculationThreads, [](HANDLE h) {
            if (WaitForSingleObject(h, 0) == WAIT_OBJECT_0) {
                CloseHandle(h);
                return true;
            }
            return false;
        });
        g_calculationThreads.push_back(thread);
    }

    NotifyItemChanged(path);
}

void StopCalculations() {
    g_stopping = true;

    std::vector<HANDLE> threads;
    {
        std::lock_guard lock(g_threadsMutex);
        threads = std::move(g_calculationThreads);
        g_calculationThreads.clear();
    }

    for (HANDLE thread : threads) {
        WaitForSingleObject(thread, INFINITE);
        CloseHandle(thread);
    }
}

// Click handling. The items view is a DirectUI window with no child windows
// for the columns, so UI Automation is used to find the clicked cell. UI
// Automation calls are made from a dedicated thread, since they must not be
// made from the thread of the window being queried.

struct HitTestResult {
    int index;
    std::wstring name;
};

UINT g_calcRequestMsg;

std::mutex g_hitTestThreadMutex;
HANDLE g_hitTestThread;
DWORD g_hitTestThreadId;

// Message hooks of the threads of items view windows. Window subclassing can't
// be used, since DirectUI replaces the window procedure after the window is
// created.
struct ThreadHook {
    HHOOK hook;
    HANDLE thread;
};

std::mutex g_threadHooksMutex;
std::unordered_map<DWORD, ThreadHook> g_threadHooks;

std::wstring GetElementString(
    IUIAutomationElement* element,
    HRESULT (STDMETHODCALLTYPE IUIAutomationElement::*getter)(BSTR*)) {
    BSTR value = nullptr;
    if (FAILED((element->*getter)(&value)) || !value) {
        return {};
    }

    std::wstring result(value, SysStringLen(value));
    SysFreeString(value);
    return result;
}

void HitTest(IUIAutomation* automation, HWND hWnd, POINT pt) {
    winrt::com_ptr<IUIAutomationElement> element;
    HRESULT hr = automation->ElementFromPoint(pt, element.put());
    if (FAILED(hr) || !element) {
        Wh_Log(L"ElementFromPoint failed: %08X", hr);
        return;
    }

    auto className = [](IUIAutomationElement* e) {
        return GetElementString(e, &IUIAutomationElement::get_CurrentClassName);
    };
    auto automationId = [](IUIAutomationElement* e) {
        return GetElementString(e,
                                &IUIAutomationElement::get_CurrentAutomationId);
    };

    winrt::com_ptr<IUIAutomationTreeWalker> walker;
    if (FAILED(automation->get_ControlViewWalker(walker.put())) || !walker) {
        return;
    }

    winrt::com_ptr<IUIAutomationElement> row;

    // In details view, each row is a "UIItem" element, and each cell is a
    // "UIProperty" element with the property canonical name as its automation
    // id.
    std::wstring elementClass = className(element.get());
    if (elementClass == L"UIProperty") {
        if (automationId(element.get()) != L"System.Size") {
            return;
        }

        walker->GetParentElement(element.get(), row.put());
    } else if (elementClass == L"UIItem") {
        // The point might be resolved to the row, check whether it's inside
        // the row's size cell.
        winrt::com_ptr<IUIAutomationElement> child;
        walker->GetFirstChildElement(element.get(), child.put());
        while (child) {
            if (automationId(child.get()) == L"System.Size") {
                RECT rect;
                if (SUCCEEDED(child->get_CurrentBoundingRectangle(&rect)) &&
                    pt.x >= rect.left && pt.x < rect.right) {
                    row = element;
                }
                break;
            }

            winrt::com_ptr<IUIAutomationElement> next;
            walker->GetNextSiblingElement(child.get(), next.put());
            child = std::move(next);
        }
    }

    if (!row || className(row.get()) != L"UIItem") {
        Wh_Log(L"Not a size cell: class=%s, id=%s", elementClass.c_str(),
               automationId(element.get()).c_str());
        return;
    }

    // The row's automation id is the item index in the view.
    std::wstring rowId = GetElementString(
        row.get(), &IUIAutomationElement::get_CurrentAutomationId);
    int index = -1;
    if (!rowId.empty()) {
        WCHAR* end;
        long value = wcstol(rowId.c_str(), &end, 10);
        if (*end == L'\0' && value >= 0) {
            index = (int)value;
        }
    }

    auto* result = new HitTestResult{
        index,
        GetElementString(row.get(), &IUIAutomationElement::get_CurrentName),
    };

    Wh_Log(L"Size cell clicked: index=%d, name=%s", result->index,
           result->name.c_str());

    if (!PostMessage(hWnd, g_calcRequestMsg, 0, (LPARAM)result)) {
        delete result;
    }
}

DWORD WINAPI HitTestThreadProc(LPVOID parameter) {
    HRESULT hrCoInit = CoInitializeEx(nullptr, COINIT_MULTITHREADED);

    // Create the message queue before signaling that the thread is ready.
    MSG msg;
    PeekMessage(&msg, nullptr, WM_USER, WM_USER, PM_NOREMOVE);
    SetEvent((HANDLE)parameter);

    winrt::com_ptr<IUIAutomation> automation;
    HRESULT hr = CoCreateInstance(CLSID_CUIAutomation, nullptr,
                                  CLSCTX_INPROC_SERVER,
                                  IID_PPV_ARGS(automation.put()));
    if (FAILED(hr)) {
        Wh_Log(L"Failed to create IUIAutomation: %08X", hr);
    }

    while (GetMessage(&msg, nullptr, 0, 0) > 0) {
        if (msg.message == WM_APP && automation) {
            POINT pt{GET_X_LPARAM(msg.lParam), GET_Y_LPARAM(msg.lParam)};
            HitTest(automation.get(), (HWND)msg.wParam, pt);
        }
    }

    automation = nullptr;

    if (SUCCEEDED(hrCoInit)) {
        CoUninitialize();
    }

    return 0;
}

void PostHitTest(HWND hWnd, POINT pt) {
    std::lock_guard lock(g_hitTestThreadMutex);

    if (!g_hitTestThread) {
        HANDLE readyEvent = CreateEvent(nullptr, TRUE, FALSE, nullptr);
        if (!readyEvent) {
            return;
        }

        g_hitTestThread = CreateThread(nullptr, 0, HitTestThreadProc,
                                       readyEvent, 0, &g_hitTestThreadId);
        if (g_hitTestThread) {
            WaitForSingleObject(readyEvent, INFINITE);
        }

        CloseHandle(readyEvent);

        if (!g_hitTestThread) {
            return;
        }
    }

    PostThreadMessage(g_hitTestThreadId, WM_APP, (WPARAM)hWnd,
                      MAKELPARAM(pt.x, pt.y));
}

void StopHitTestThread() {
    std::lock_guard lock(g_hitTestThreadMutex);

    if (g_hitTestThread) {
        PostThreadMessage(g_hitTestThreadId, WM_QUIT, 0, 0);
        WaitForSingleObject(g_hitTestThread, INFINITE);
        CloseHandle(g_hitTestThread);
        g_hitTestThread = nullptr;
    }
}

IShellBrowser* GetShellBrowser(HWND hWnd) {
    for (HWND ancestor = GetParent(hWnd); ancestor;
         ancestor = GetParent(ancestor)) {
        WCHAR className[64];
        if (!GetClassName(ancestor, className, ARRAYSIZE(className))) {
            continue;
        }

        if (wcscmp(className, L"ShellTabWindowClass") == 0 ||
            wcscmp(className, L"CabinetWClass") == 0 ||
            wcscmp(className, L"#32770") == 0) {
            // CWM_GETISHELLBROWSER, returns a non-AddRef'd pointer.
            auto* shellBrowser =
                (IShellBrowser*)SendMessage(ancestor, WM_USER + 7, 0, 0);
            if (shellBrowser) {
                return shellBrowser;
            }
        }
    }

    return nullptr;
}

winrt::com_ptr<IShellItem> FindViewItem(IFolderView2* folderView,
                                        const HitTestResult& hitTest) {
    auto nameMatches = [&](IShellItem* item) {
        PWSTR name;
        if (FAILED(item->GetDisplayName(SIGDN_NORMALDISPLAY, &name))) {
            return false;
        }

        bool matches = hitTest.name == name;
        CoTaskMemFree(name);
        return matches;
    };

    winrt::com_ptr<IShellItem> item;
    if (hitTest.index >= 0 &&
        SUCCEEDED(folderView->GetItem(hitTest.index,
                                      IID_PPV_ARGS(item.put()))) &&
        item && nameMatches(item.get())) {
        return item;
    }

    // The index didn't match, look for a unique item with the same name.
    int count;
    if (FAILED(folderView->ItemCount(SVGIO_ALLVIEW, &count))) {
        return nullptr;
    }

    winrt::com_ptr<IShellItem> found;
    for (int i = 0; i < count; i++) {
        winrt::com_ptr<IShellItem> candidate;
        if (SUCCEEDED(
                folderView->GetItem(i, IID_PPV_ARGS(candidate.put()))) &&
            candidate && nameMatches(candidate.get())) {
            if (found) {
                return nullptr;
            }

            found = std::move(candidate);
        }
    }

    return found;
}

void OnCalcRequest(HWND hWnd, const HitTestResult& hitTest) {
    IShellBrowser* shellBrowser = GetShellBrowser(hWnd);
    if (!shellBrowser) {
        Wh_Log(L"No shell browser");
        return;
    }

    winrt::com_ptr<IShellView> shellView;
    if (FAILED(shellBrowser->QueryActiveShellView(shellView.put())) ||
        !shellView) {
        return;
    }

    // Make sure that the active view is the one that was clicked.
    HWND shellViewWnd;
    if (FAILED(shellView->GetWindow(&shellViewWnd)) ||
        shellViewWnd != GetParent(hWnd)) {
        Wh_Log(L"Not the active view");
        return;
    }

    auto folderView = shellView.try_as<IFolderView2>();
    if (!folderView) {
        return;
    }

    auto item = FindViewItem(folderView.get(), hitTest);
    if (!item) {
        Wh_Log(L"Item not found");
        return;
    }

    SFGAOF attributes;
    if (FAILED(item->GetAttributes(SFGAO_FOLDER | SFGAO_FILESYSTEM |
                                       SFGAO_STREAM,
                                   &attributes)) ||
        (attributes & (SFGAO_FOLDER | SFGAO_FILESYSTEM | SFGAO_STREAM)) !=
            (SFGAO_FOLDER | SFGAO_FILESYSTEM)) {
        return;
    }

    PWSTR path;
    if (FAILED(item->GetDisplayName(SIGDN_FILESYSPATH, &path))) {
        return;
    }

    StartCalculation(path);
    CoTaskMemFree(path);
}

// Screen coordinates of the last primary button press.
thread_local POINT t_buttonDownPoint;
thread_local bool t_buttonDownValid;

void OnPrimaryButtonDown(POINT screenPt, bool modifiersPressed) {
    t_buttonDownValid = !modifiersPressed;
    t_buttonDownPoint = screenPt;
}

void OnPrimaryButtonUp(HWND hWnd, POINT screenPt) {
    if (!t_buttonDownValid) {
        return;
    }

    t_buttonDownValid = false;

    if (abs(screenPt.x - t_buttonDownPoint.x) >
            GetSystemMetrics(SM_CXDRAG) ||
        abs(screenPt.y - t_buttonDownPoint.y) > GetSystemMetrics(SM_CYDRAG)) {
        return;
    }

    PostHitTest(hWnd, screenPt);
}

bool IsModifierKeyPressed() {
    return GetKeyState(VK_SHIFT) < 0 || GetKeyState(VK_CONTROL) < 0 ||
           GetKeyState(VK_MENU) < 0;
}

bool IsItemsViewWindow(HWND hWnd);

void HandleThreadMessage(MSG* msg) {
    HWND hWnd = msg->hwnd;

    switch (msg->message) {
        // Mouse input can arrive either as legacy mouse messages or as pointer
        // messages, depending on whether mouse in pointer is enabled.
        case WM_LBUTTONDOWN:
        case WM_LBUTTONUP: {
            if (!IsItemsViewWindow(hWnd)) {
                return;
            }

            POINT pt{GET_X_LPARAM(msg->lParam), GET_Y_LPARAM(msg->lParam)};
            ClientToScreen(hWnd, &pt);
            if (msg->message == WM_LBUTTONDOWN) {
                OnPrimaryButtonDown(pt, IsModifierKeyPressed());
            } else {
                OnPrimaryButtonUp(hWnd, pt);
            }
            return;
        }

        case WM_POINTERDOWN:
        case WM_POINTERUP: {
            if (!IsItemsViewWindow(hWnd)) {
                return;
            }

            POINT pt{GET_X_LPARAM(msg->lParam), GET_Y_LPARAM(msg->lParam)};
            if (msg->message == WM_POINTERDOWN) {
                if (IS_POINTER_FIRSTBUTTON_WPARAM(msg->wParam)) {
                    OnPrimaryButtonDown(pt, IsModifierKeyPressed());
                }
            } else {
                // The button flag of the released button is already cleared,
                // so rely on the button down state.
                OnPrimaryButtonUp(hWnd, pt);
            }
            return;
        }
    }

    if (msg->message == g_calcRequestMsg && g_calcRequestMsg) {
        std::unique_ptr<HitTestResult> hitTest((HitTestResult*)msg->lParam);
        // Don't let the window see the message.
        msg->message = WM_NULL;
        OnCalcRequest(hWnd, *hitTest);
    }
}

LRESULT CALLBACK GetMessageHookProc(int nCode, WPARAM wParam, LPARAM lParam) {
    if (nCode == HC_ACTION && wParam == PM_REMOVE) {
        HandleThreadMessage((MSG*)lParam);
    }

    return CallNextHookEx(nullptr, nCode, wParam, lParam);
}

bool IsItemsViewWindow(HWND hWnd) {
    WCHAR className[64];
    if (!GetClassName(hWnd, className, ARRAYSIZE(className)) ||
        wcscmp(className, L"DirectUIHWND") != 0) {
        return false;
    }

    HWND parent = GetParent(hWnd);
    return parent &&
           GetClassName(parent, className, ARRAYSIZE(className)) &&
           wcscmp(className, L"SHELLDLL_DefView") == 0;
}

void HookItemsViewThread(HWND hWnd) {
    DWORD threadId = GetWindowThreadProcessId(hWnd, nullptr);
    if (!threadId) {
        return;
    }

    std::lock_guard lock(g_threadHooksMutex);

    auto it = g_threadHooks.find(threadId);
    if (it != g_threadHooks.end()) {
        // Thread ids can be reused, make sure the hooked thread is still
        // alive.
        if (WaitForSingleObject(it->second.thread, 0) != WAIT_OBJECT_0) {
            return;
        }

        UnhookWindowsHookEx(it->second.hook);
        CloseHandle(it->second.thread);
        g_threadHooks.erase(it);
    }

    HANDLE thread = OpenThread(SYNCHRONIZE, FALSE, threadId);
    if (!thread) {
        return;
    }

    HHOOK hook = SetWindowsHookEx(WH_GETMESSAGE, GetMessageHookProc, nullptr,
                                  threadId);
    if (!hook) {
        Wh_Log(L"SetWindowsHookEx failed: %u", GetLastError());
        CloseHandle(thread);
        return;
    }

    g_threadHooks[threadId] = {hook, thread};
    Wh_Log(L"Hooked items view thread %u", threadId);
}

using CreateWindowExW_t = decltype(&CreateWindowExW);
CreateWindowExW_t CreateWindowExW_Original;
HWND WINAPI CreateWindowExW_Hook(DWORD dwExStyle,
                                 LPCWSTR lpClassName,
                                 LPCWSTR lpWindowName,
                                 DWORD dwStyle,
                                 int X,
                                 int Y,
                                 int nWidth,
                                 int nHeight,
                                 HWND hWndParent,
                                 HMENU hMenu,
                                 HINSTANCE hInstance,
                                 LPVOID lpParam) {
    HWND hWnd = CreateWindowExW_Original(dwExStyle, lpClassName, lpWindowName,
                                         dwStyle, X, Y, nWidth, nHeight,
                                         hWndParent, hMenu, hInstance, lpParam);
    if (hWnd && hWndParent && IsItemsViewWindow(hWnd)) {
        HookItemsViewThread(hWnd);
    }

    return hWnd;
}

BOOL CALLBACK HookExistingChildWindowsProc(HWND hWnd, LPARAM lParam) {
    if (IsItemsViewWindow(hWnd)) {
        HookItemsViewThread(hWnd);
    }
    return TRUE;
}

BOOL CALLBACK HookExistingWindowsProc(HWND hWnd, LPARAM lParam) {
    DWORD processId;
    if (GetWindowThreadProcessId(hWnd, &processId) &&
        processId == GetCurrentProcessId()) {
        EnumChildWindows(hWnd, HookExistingChildWindowsProc, 0);
    }
    return TRUE;
}

void HookExistingWindows() {
    EnumWindows(HookExistingWindowsProc, 0);
}

void Init() {
    g_calcRequestMsg =
        RegisterWindowMessage(L"Windhawk_CalcRequest_" WH_MOD_ID);

    WindhawkUtils::SetFunctionHook(CreateWindowExW, CreateWindowExW_Hook,
                                   &CreateWindowExW_Original);
}

void Uninit() {
    {
        std::lock_guard lock(g_threadHooksMutex);
        for (auto& [threadId, threadHook] : g_threadHooks) {
            UnhookWindowsHookEx(threadHook.hook);
            CloseHandle(threadHook.thread);
        }
        g_threadHooks.clear();
    }

    StopHitTestThread();
    StopCalculations();
}

}  // namespace OnClick

#pragma endregion  // on_click

using CFSFolder__GetSize_t = HRESULT(WINAPI*)(void* pCFSFolder,
                                              const ITEMID_CHILD* itemidChild,
                                              const void* idFolder,
                                              PROPVARIANT* propVariant);
CFSFolder__GetSize_t CFSFolder__GetSize_Original;
HRESULT WINAPI CFSFolder__GetSize_Hook(void* pCFSFolder,
                                       const ITEMID_CHILD* itemidChild,
                                       const void* idFolder,
                                       PROPVARIANT* propVariant) {
    auto hookScope = hookRefCountScope();

    HRESULT ret = CFSFolder__GetSize_Original(pCFSFolder, itemidChild, idFolder,
                                              propVariant);
    // The folder walk reports links to folders as items without entering
    // them, and querying their size gets here. Leave them out of the total.
    if (g_inCRecursiveFolderOperation_Prepare ||
        g_inCRecursiveFolderOperation_Do || g_inCalculateFolderSize ||
        ret != S_OK || propVariant->vt != VT_EMPTY) {
        return ret;
    }

    switch (g_settings.calculateFolderSizes) {
        case CalculateFolderSizes::disabled:
            return ret;

        case CalculateFolderSizes::withShiftKey:
            if (GetAsyncKeyState(VK_SHIFT) >= 0) {
                return ret;
            }
            break;

        case CalculateFolderSizes::everything:
        case CalculateFolderSizes::always:
            break;

        case CalculateFolderSizes::onClick:
            return OnClick::GetSize(pCFSFolder, itemidChild, propVariant);
    }

    Wh_Log(L">");

    winrt::com_ptr<IShellFolder2> shellFolder2;
    HRESULT hr =
        ((IUnknown*)pCFSFolder)
            ->QueryInterface(IID_IShellFolder2, shellFolder2.put_void());
    if (FAILED(hr) || !shellFolder2) {
        Wh_Log(L"Failed: %08X", hr);
        return S_OK;
    }

    auto shellFolder2Vector = GetVectorFromIShellFolder(shellFolder2.get());
    if (shellFolder2Vector.empty() ||
        shellFolder2Vector != g_cacheShellFolder ||
        GetTickCount() - g_cacheShellFolderLastUsedTickCount > 1000) {
        Wh_Log(L"Clearing cache");
        g_cacheShellFolderSizes.clear();
    }

    g_cacheShellFolder = std::move(shellFolder2Vector);

    auto cacheKey = PIDLToVector(itemidChild);
    auto cacheIt = g_cacheShellFolderSizes.find(cacheKey);
    std::optional<ULONGLONG> folderSize;

    if (cacheIt == g_cacheShellFolderSizes.end()) {
        winrt::com_ptr<IShellFolder2> childFolder;
        hr = shellFolder2->BindToObject(itemidChild, nullptr,
                                        IID_PPV_ARGS(childFolder.put()));
        if (FAILED(hr) || !childFolder) {
            Wh_Log(L"Failed: %08X", hr);
        } else if (g_settings.calculateFolderSizes ==
                   CalculateFolderSizes::everything) {
            const auto path = GetFolderPathFromIShellFolder(childFolder.get());
            if (!path.empty()) {
                Wh_Log(L"Getting size for %s", path.c_str());

                int64_t size;
                unsigned result =
                    Everything4Wh_GetFileSize(path.c_str(), &size);

                // Regular reparse points are indexed with size 0, and
                // ES_QUERY_ZERO_SIZE_REPARSE_POINT is returned when querying
                // the link itself. Subfolders of reparse points aren't indexed,
                // so ES_QUERY_NO_INDEX is returned in this case.
                //
                // Avoid resolving network folders (UNC paths and mapped network
                // drives) which are not indexed as it can be slow, and will be
                // done for all folders if the network host isn't indexed.
                // Links to network folders aren't resolved either, since that
                // can block for a long time, e.g. until a NAS disk spins up.
                // Their target is read from the link and queried directly.
                std::wstring networkTarget;
                if (result == ES_QUERY_ZERO_SIZE_REPARSE_POINT) {
                    networkTarget = GetReparsePointNetworkTarget(path.c_str());
                }

                if (!networkTarget.empty()) {
                    Wh_Log(L"Trying network link target %s",
                           networkTarget.c_str());
                    result = Everything4Wh_GetFileSize(
                        networkTarget.c_str(), &size,
                        /*checkReparsePoint=*/false);
                } else if (result == ES_QUERY_ZERO_SIZE_REPARSE_POINT ||
                           (result == ES_QUERY_NO_INDEX &&
                            !IsNetworkPath(path.c_str()))) {
                    Wh_Log(L"Resolving path due to status: %s",
                           g_gsQueryStatus[result]);

                    auto resolved = ResolvePath(path.c_str());
                    if (resolved.empty()) {
                        Wh_Log(L"Failed to resolve path");
                    } else if (resolved == path) {
                        Wh_Log(L"Path is already resolved");

                        // In some cases, reparse points are indexed with the
                        // real size. In these cases, it was observed that the
                        // path resolves to itself. An example is OneDrive, see:
                        // https://github.com/ramensoftware/windhawk-mods/issues/1527
                        if (result == ES_QUERY_ZERO_SIZE_REPARSE_POINT) {
                            size = 0;
                            result = ES_QUERY_OK;
                        }
                    } else {
                        Wh_Log(L"Trying resolved path %s", resolved.c_str());
                        result =
                            Everything4Wh_GetFileSize(resolved.c_str(), &size);
                    }
                }

                if (result == ES_QUERY_OK) {
                    folderSize = size;
                } else {
                    Wh_Log(L"Failed to get size: %s", g_gsQueryStatus[result]);
                }
            } else {
                Wh_Log(L"Failed to get path");
            }
        } else {
            g_inCalculateFolderSize = true;
            folderSize = CalculateFolderSize(childFolder.get());
            g_inCalculateFolderSize = false;
        }

        g_cacheShellFolderSizes[std::move(cacheKey)] = folderSize;
    } else {
        Wh_Log(L"Using cached size");
        folderSize = cacheIt->second;
    }

    g_cacheShellFolderLastUsedTickCount = GetTickCount();

    if (folderSize) {
        propVariant->uhVal.QuadPart = *folderSize;
        propVariant->vt = VT_UI8;
        Wh_Log(L"Done: %I64u", propVariant->uhVal.QuadPart);
    }

    return S_OK;
}

using CRecursiveFolderOperation_Prepare_t = HRESULT(__thiscall*)(void* pThis);
CRecursiveFolderOperation_Prepare_t CRecursiveFolderOperation_Prepare_Original;
HRESULT __thiscall CRecursiveFolderOperation_Prepare_Hook(void* pThis) {
    auto hookScope = hookRefCountScope();

    g_inCRecursiveFolderOperation_Prepare = true;

    HRESULT ret = CRecursiveFolderOperation_Prepare_Original(pThis);

    g_inCRecursiveFolderOperation_Prepare = false;

    return ret;
}

using CRecursiveFolderOperation_Do_t = HRESULT(__thiscall*)(void* pThis);
CRecursiveFolderOperation_Do_t CRecursiveFolderOperation_Do_Original;
HRESULT __thiscall CRecursiveFolderOperation_Do_Hook(void* pThis) {
    auto hookScope = hookRefCountScope();

    g_inCRecursiveFolderOperation_Do = true;

    HRESULT ret = CRecursiveFolderOperation_Do_Original(pThis);

    g_inCRecursiveFolderOperation_Do = false;

    return ret;
}

using CDefCollection_Item_GetValue_t =
    HRESULT(WINAPI*)(void* pThis,
                     const void* itemKey,
                     int valueAccessMode,
                     const PROPERTYKEY* key,
                     PROPVARIANT* propVariant,
                     int* valueState);
CDefCollection_Item_GetValue_t CDefCollection_Item_GetValue_Original;
HRESULT WINAPI CDefCollection_Item_GetValue_Hook(void* pThis,
                                                 const void* itemKey,
                                                 int valueAccessMode,
                                                 const PROPERTYKEY* key,
                                                 PROPVARIANT* propVariant,
                                                 int* valueState) {
    auto hookScope = hookRefCountScope();

    bool prevInItemGetValueSize = g_inCDefCollection_Item_GetValue_Size;
    g_inCDefCollection_Item_GetValue_Size =
        IsEqualPropertyKey(*key, kPKEY_Size);

    HRESULT ret = CDefCollection_Item_GetValue_Original(
        pThis, itemKey, valueAccessMode, key, propVariant, valueState);

    g_inCDefCollection_Item_GetValue_Size = prevInItemGetValueSize;

    return ret;
}

// The GIPTYPE value which makes _GetItemProperty extract the value if it isn't
// cached or the cached value is dirty.
constexpr int kGipTypeExtract = 0;

using CDefCollection__GetItemProperty_t =
    HRESULT(__thiscall*)(void* pThis,
                         void* itemStore,
                         const void* itemKey,
                         int gipType,
                         const PROPERTYKEY* key,
                         int* dirty,
                         PROPVARIANT* propVariant);
CDefCollection__GetItemProperty_t CDefCollection__GetItemProperty_Original;
HRESULT __thiscall CDefCollection__GetItemProperty_Hook(
    void* pThis,
    void* itemStore,
    const void* itemKey,
    int gipType,
    const PROPERTYKEY* key,
    int* dirty,
    PROPVARIANT* propVariant) {
    auto hookScope = hookRefCountScope();

    HRESULT ret = CDefCollection__GetItemProperty_Original(
        pThis, itemStore, itemKey, gipType, key, dirty, propVariant);

    // When Item_GetValue only looks up the cached size, on a cache miss it
    // takes the size from the item's WIN32_FIND_DATA, which has no size for
    // folders. Extract the size instead, which goes through
    // CFSFolder::_GetSize.
    if (!g_inCDefCollection_Item_GetValue_Size || gipType == kGipTypeExtract ||
        (SUCCEEDED(ret) && !(dirty && *dirty)) ||
        !IsEqualPropertyKey(*key, kPKEY_Size)) {
        return ret;
    }

    Wh_Log(L">");

    PropVariantClear(propVariant);
    ret = CDefCollection__GetItemProperty_Original(
        pThis, itemStore, itemKey, kGipTypeExtract, key, nullptr, propVariant);
    if (SUCCEEDED(ret) && dirty) {
        *dirty = 0;
    }

    return ret;
}

using CFSFolder_MapColumnToSCID_t = HRESULT(WINAPI*)(void* pCFSFolder,
                                                     int column,
                                                     PROPERTYKEY* scid);
CFSFolder_MapColumnToSCID_t CFSFolder_MapColumnToSCID_Original;

using CFSFolder_GetDetailsEx_t = HRESULT(WINAPI*)(void* pCFSFolder,
                                                  const ITEMID_CHILD* itemid,
                                                  const PROPERTYKEY* scid,
                                                  VARIANT* value);
CFSFolder_GetDetailsEx_t CFSFolder_GetDetailsEx_Original;

using CFSFolder_CompareIDs_t =
    HRESULT(WINAPI*)(void* pCFSFolder,
                     int column,
                     const ITEMIDLIST_RELATIVE* itemid1,
                     const ITEMIDLIST_RELATIVE* itemid2);
CFSFolder_CompareIDs_t CFSFolder_CompareIDs_Original;
HRESULT WINAPI CFSFolder_CompareIDs_Hook(void* pCFSFolder,
                                         int column,
                                         const ITEMIDLIST_RELATIVE* itemid1,
                                         const ITEMIDLIST_RELATIVE* itemid2) {
    auto hookScope = hookRefCountScope();

    auto original = [=]() {
        return CFSFolder_CompareIDs_Original(pCFSFolder, column, itemid1,
                                             itemid2);
    };

    if (!itemid1 || !itemid2 || !g_settings.sortSizesMixFolders) {
        return original();
    }

    PROPERTYKEY columnSCID;
    if (FAILED(CFSFolder_MapColumnToSCID_Original(pCFSFolder, column,
                                                  &columnSCID)) ||
        !IsEqualPropertyKey(columnSCID, kPKEY_Size)) {
        return original();
    }

    _variant_t value1;
    _variant_t value2;
    bool succeeded =
        SUCCEEDED(CFSFolder_GetDetailsEx_Original(
            pCFSFolder, itemid1, &columnSCID, value1.GetAddress())) &&
        value1.vt == VT_UI8 &&
        SUCCEEDED(CFSFolder_GetDetailsEx_Original(
            pCFSFolder, itemid2, &columnSCID, value2.GetAddress())) &&
        value2.vt == VT_UI8;

    if (!succeeded) {
        return original();
    }

    ULONGLONG size1 = value1.ullVal;
    ULONGLONG size2 = value2.ullVal;

    if (size1 > size2) {
        return 1;
    } else if (size1 < size2) {
        return 0xFFFF;
    } else {
        return 0;
    }
}

using CFSFolder_GetFormatForDisplayFlags_t = HRESULT(
    WINAPI*)(void* pThis, const PROPERTYKEY* key, PROPDESC_FORMAT_FLAGS* pdff);
CFSFolder_GetFormatForDisplayFlags_t
    CFSFolder_GetFormatForDisplayFlags_Original;
HRESULT WINAPI
CFSFolder_GetFormatForDisplayFlags_Hook(void* pThis,
                                        const PROPERTYKEY* key,
                                        PROPDESC_FORMAT_FLAGS* pdff) {
    auto hookScope = hookRefCountScope();

    HRESULT ret = CFSFolder_GetFormatForDisplayFlags_Original(pThis, key, pdff);
    if (FAILED(ret) || !IsEqualPropertyKey(*key, kPKEY_Size)) {
        return ret;
    }

    Wh_Log(L">");

    // Without flags from the folder, the view uses its default flags, which
    // are KB-only in details.
    *pdff = PDFF_DEFAULT;
    return E_NOTIMPL;
}

bool StartsWithCaseInsensitive(std::wstring_view str,
                               std::wstring_view prefix) {
    return str.size() >= prefix.size() &&
           _wcsnicmp(str.data(), prefix.data(), prefix.size()) == 0;
}

// https://github.com/valinet/wh-mods/blob/61319815c7e018e392a08077dc364559548ade02/mods/valinet-unserver.wh.cpp#L95
// https://stackoverflow.com/questions/937044/determine-path-to-registry-key-from-hkey-handle-in-c
std::wstring GetPathFromHKEY(HKEY key) {
    if (!key) {
        return {};
    }

    using NtQueryKey_t = NTSTATUS(NTAPI*)(
        HANDLE KeyHandle, int KeyInformationClass, PVOID KeyInformation,
        ULONG Length, PULONG ResultLength);
    static NtQueryKey_t pNtQueryKey = []() {
        HMODULE hNtdll = GetModuleHandle(L"ntdll.dll");
        if (hNtdll) {
            return (NtQueryKey_t)GetProcAddress(hNtdll, "NtQueryKey");
        }
        return (NtQueryKey_t) nullptr;
    }();

    if (!pNtQueryKey) {
        return {};
    }

    constexpr int kKeyNameInformation = 3;

    ULONG size = 0;
    NTSTATUS result = pNtQueryKey(key, kKeyNameInformation, nullptr, 0, &size);
    if (result != STATUS_BUFFER_TOO_SMALL) {
        return {};
    }

    std::vector<BYTE> buffer(size);
    result = pNtQueryKey(key, kKeyNameInformation, buffer.data(), size, &size);
    if (result != STATUS_SUCCESS || size < sizeof(ULONG)) {
        return {};
    }

    // The buffer contains a KEY_NAME_INFORMATION structure:
    // ULONG NameLength (4 bytes) + WCHAR Name[1].
    ULONG nameLength = *reinterpret_cast<ULONG*>(buffer.data());
    if (size < sizeof(ULONG) + nameLength) {
        return {};
    }

    PCWSTR name = reinterpret_cast<PCWSTR>(buffer.data() + sizeof(ULONG));
    return std::wstring(name, nameLength / sizeof(WCHAR));
}

bool MatchesClassSubkey(HKEY hKey, std::wstring_view classSubKey) {
    std::wstring keyPath = GetPathFromHKEY(hKey);
    std::wstring_view keyPathSuffix = keyPath;

    constexpr std::wstring_view kRegistryMachinePrefix =
        L"\\REGISTRY\\MACHINE\\SOFTWARE\\Classes\\"sv;
    constexpr std::wstring_view kRegistryUserPrefix = L"\\REGISTRY\\USER\\"sv;

    if (StartsWithCaseInsensitive(keyPathSuffix, kRegistryMachinePrefix)) {
        // Remove "\REGISTRY\MACHINE\SOFTWARE\Classes\" prefix.
        keyPathSuffix.remove_prefix(kRegistryMachinePrefix.size());
    } else if (StartsWithCaseInsensitive(keyPathSuffix, kRegistryUserPrefix)) {
        // Remove "\REGISTRY\USER\" prefix.
        keyPathSuffix.remove_prefix(kRegistryUserPrefix.size());

        // Remove "<SID>_Classes\" prefix for non-empty SID.
        size_t firstBackslash = keyPathSuffix.find(L'\\');
        if (firstBackslash == std::wstring_view::npos) {
            return false;
        }

        constexpr std::wstring_view kClassesSuffix = L"_Classes"sv;
        if (firstBackslash > kClassesSuffix.size() &&
            _wcsnicmp(
                keyPathSuffix.data() + firstBackslash - kClassesSuffix.size(),
                kClassesSuffix.data(), kClassesSuffix.size()) == 0) {
            keyPathSuffix.remove_prefix(firstBackslash + 1);
        } else {
            return false;
        }
    } else {
        return false;
    }

    return keyPathSuffix.size() == classSubKey.size() &&
           _wcsnicmp(keyPathSuffix.data(), classSubKey.data(),
                     classSubKey.size()) == 0;
}

using RegQueryValueExW_t = decltype(&RegQueryValueExW);
RegQueryValueExW_t RegQueryValueExW_Original;
LSTATUS WINAPI RegQueryValueExW_Hook(HKEY hKey,
                                     LPCWSTR lpValueName,
                                     LPDWORD lpReserved,
                                     LPDWORD lpType,
                                     LPBYTE lpData,
                                     LPDWORD lpcbData) {
    // Improve support for folder sizes in:
    // * Folder views (in addition to details): Tiles, Content
    // * Details pane (enabled via OldNewExplorer)
    // * Status bar
    //
    // https://github.com/ramensoftware/windhawk-mods/issues/2491#issuecomment-3762519795
    static const struct {
        PCWSTR name;
        std::wstring_view classSubkey;
        DWORD (*getMaxSize)();
        std::optional<std::wstring_view> (*getReplacementData)(
            std::wstring_view existingData);
    } replacements[]{
        {
            L"ContentViewModeForBrowse",
            L"Folder"sv,
            []() -> DWORD {
                return sizeof(
                    LR"(prop:~System.ItemNameDisplay;~System.LayoutPattern.PlaceHolder;~System.LayoutPattern.PlaceHolder;~System.LayoutPattern.PlaceHolder;System.DateModified;System.Size)");
            },
            [](std::wstring_view existingData)
                -> std::optional<std::wstring_view> {
                if (existingData ==
                    LR"(prop:~System.ItemNameDisplay;~System.LayoutPattern.PlaceHolder;~System.LayoutPattern.PlaceHolder;~System.LayoutPattern.PlaceHolder;System.DateModified)"sv) {
                    return LR"(prop:~System.ItemNameDisplay;~System.LayoutPattern.PlaceHolder;~System.LayoutPattern.PlaceHolder;~System.LayoutPattern.PlaceHolder;System.DateModified;System.Size)"sv;
                }
                return std::nullopt;
            },
        },
        {
            L"ContentViewModeForSearch",
            L"Folder"sv,
            []() -> DWORD {
                return sizeof(
                    LR"(prop:~System.ItemNameDisplay;System.DateModified;~System.ItemFolderPathDisplay;System.Size)");
            },
            [](std::wstring_view existingData)
                -> std::optional<std::wstring_view> {
                if (existingData ==
                    LR"(prop:~System.ItemNameDisplay;System.DateModified;~System.ItemFolderPathDisplay)"sv) {
                    return LR"(prop:~System.ItemNameDisplay;System.DateModified;~System.ItemFolderPathDisplay;System.Size)"sv;
                }
                return std::nullopt;
            },
        },
        {
            L"TileInfo",
            L"Folder"sv,
            []() -> DWORD {
                return sizeof(
                    LR"(prop:System.Title;System.HomeGroupSharingStatus;System.Size)");
            },
            [](std::wstring_view existingData)
                -> std::optional<std::wstring_view> {
                if (existingData == LR"(prop:System.Title)"sv) {
                    return LR"(prop:System.Title;System.Size)"sv;
                }
                if (existingData ==
                    LR"(prop:System.Title;System.HomeGroupSharingStatus)"sv) {
                    return LR"(prop:System.Title;System.HomeGroupSharingStatus;System.Size)"sv;
                }
                return std::nullopt;
            },
        },
        {
            L"PreviewDetails",
            L"Directory"sv,
            []() -> DWORD {
                return sizeof(
                    LR"(prop:System.DateModified;System.Size;System.DateCreated;*System.SharedWith;*System.StorageProviderState;*System.OfflineAvailability;*System.OfflineStatus)");
            },
            [](std::wstring_view existingData)
                -> std::optional<std::wstring_view> {
                if (existingData ==
                    LR"(prop:System.DateModified;*System.SharedWith;*System.StorageProviderState;*System.OfflineAvailability;*System.OfflineStatus)"sv) {
                    return LR"(prop:System.DateModified;System.Size;System.DateCreated;*System.SharedWith;*System.StorageProviderState;*System.OfflineAvailability;*System.OfflineStatus)"sv;
                }
                return std::nullopt;
            },
        },
        {
            L"StatusBar",
            L"Directory"sv,
            []() -> DWORD {
                return sizeof(
                    LR"(prop:~System.StatusBarViewItemCount;~System.Size;~System.StatusBarSelectedItemCount;~System.StatusBarItemAvailability;System.StatusBarStorageProviderError;System.StatusIcons;System.Sync.ItemState;~System.Sync.GlobalActivityMessage;~System.Sync.LastSyncedMessage)");
            },
            [](std::wstring_view existingData)
                -> std::optional<std::wstring_view> {
                if (existingData.empty()) {
                    return LR"(prop:~System.StatusBarViewItemCount;~System.Size;~System.StatusBarSelectedItemCount;~System.StatusBarItemAvailability;System.StatusBarStorageProviderError;System.StatusIcons;System.Sync.ItemState;~System.Sync.GlobalActivityMessage;~System.Sync.LastSyncedMessage)"sv;
                }
                return std::nullopt;
            },
        },
    };

    // Save the original buffer size before calling the original function, as
    // lpcbData is overwritten with the actual data size on output.
    DWORD dataBufferSize = (lpData && lpcbData) ? *lpcbData : 0;

    LSTATUS ret = RegQueryValueExW_Original(hKey, lpValueName, lpReserved,
                                            lpType, lpData, lpcbData);
    if (ret != ERROR_SUCCESS && ret != ERROR_MORE_DATA &&
        ret != ERROR_FILE_NOT_FOUND) {
        return ret;
    }

    if (!lpValueName) {
        return ret;
    }

    const auto replacementIt =
        std::find_if(std::begin(replacements), std::end(replacements),
                     [lpValueName](const auto& replacement) {
                         return _wcsicmp(lpValueName, replacement.name) == 0;
                     });
    if (replacementIt == std::end(replacements)) {
        return ret;
    }

    const auto& replacement = *replacementIt;

    if (ret == ERROR_FILE_NOT_FOUND && !replacement.getReplacementData(L"")) {
        return ret;
    }

    if (!MatchesClassSubkey(hKey, replacement.classSubkey)) {
        return ret;
    }

    if (ret == ERROR_FILE_NOT_FOUND) {
        auto replacementData = replacement.getReplacementData(L"");
        if (!replacementData) {
            return ret;
        }

        Wh_Log(L"%s value is absent, providing replacement", replacement.name);

        DWORD requiredSize = (replacementData->size() + 1) * sizeof(WCHAR);

        if (lpType) {
            *lpType = REG_SZ;
        }

        if (!lpData || !lpcbData) {
            if (lpData && !lpcbData) {
                // Shouldn't happen per documentation.
                return ret;
            }
            if (lpcbData) {
                *lpcbData = requiredSize;
            }
            return ERROR_SUCCESS;
        }

        if (dataBufferSize < requiredSize) {
            Wh_Log(L"Not enough space for %s, available=%u", replacement.name,
                   dataBufferSize);
            *lpcbData = requiredSize;
            return ERROR_MORE_DATA;
        }

        Wh_Log(L"Returning value for %s: %.*s", replacement.name,
               static_cast<int>(replacementData->size()),
               replacementData->data());

        memcpy(lpData, replacementData->data(),
               replacementData->size() * sizeof(WCHAR));
        reinterpret_cast<PWSTR>(lpData)[replacementData->size()] = L'\0';
        *lpcbData = requiredSize;

        return ERROR_SUCCESS;
    }

    Wh_Log(L"%s value is queried, providing replacement", replacement.name);

    if (ret == ERROR_MORE_DATA || !lpData || !lpcbData) {
        if (lpcbData) {
            *lpcbData = std::max(*lpcbData, replacement.getMaxSize());
        }
        return ret;
    }

    // Check if the retrieved value matches the expected value.
    PCWSTR retrievedValue = reinterpret_cast<PCWSTR>(lpData);
    if (*lpcbData < sizeof(WCHAR) ||
        retrievedValue[*lpcbData / sizeof(WCHAR) - 1] != L'\0') {
        Wh_Log(L"Retrieved value is not null-terminated for %s",
               replacement.name);
        return ret;
    }

    auto replacementData = replacement.getReplacementData(retrievedValue);
    if (!replacementData) {
        Wh_Log(L"Not replacing %s value: %s", replacement.name, retrievedValue);
        return ret;
    }

    // Check if there's enough space to append the value.
    DWORD requiredSize = (replacementData->size() + 1) * sizeof(WCHAR);
    if (dataBufferSize < requiredSize) {
        Wh_Log(L"Not enough space to append, available=%u", dataBufferSize);
        *lpcbData = requiredSize;
        return ERROR_MORE_DATA;
    }

    // Replace the value.
    Wh_Log(L"Replacing %s value: %s -> %.*s", replacement.name, retrievedValue,
           static_cast<int>(replacementData->size()), replacementData->data());
    memcpy(lpData, replacementData->data(),
           replacementData->size() * sizeof(WCHAR));
    reinterpret_cast<PWSTR>(lpData)[replacementData->size()] = L'\0';
    *lpcbData = requiredSize;

    return ret;
}

using SHOpenFolderAndSelectItems_t = decltype(&SHOpenFolderAndSelectItems);
SHOpenFolderAndSelectItems_t SHOpenFolderAndSelectItems_Original;
HRESULT WINAPI SHOpenFolderAndSelectItems_Hook(LPCITEMIDLIST pidlFolder,
                                               UINT cidl,
                                               LPCITEMIDLIST* apidl,
                                               DWORD dwFlags) {
    Wh_Log(L">");

    // If the current thread is the UI thread, run the function in a new thread
    // to prevent a deadlock. See:
    // https://voidtools.com/forum/viewtopic.php?p=71433#p71433

    bool isUiThread = false;

    EnumThreadWindows(
        GetCurrentThreadId(),
        [](HWND hWnd, LPARAM lParam) WINAPI -> BOOL {
            constexpr WCHAR kClassNamePrefix[] =
                L"EVERYTHING_TASKBAR_NOTIFICATION";
            constexpr size_t kClassNameLen = ARRAYSIZE(kClassNamePrefix) - 1;

            bool& isUiThread = *(bool*)lParam;

            WCHAR szClassName[64];
            if (GetClassName(hWnd, szClassName, ARRAYSIZE(szClassName)) == 0) {
                return TRUE;
            }

            if (_wcsnicmp(kClassNamePrefix, szClassName, kClassNameLen) == 0) {
                isUiThread = true;
                return FALSE;
            }

            return TRUE;
        },
        (LPARAM)&isUiThread);

    if (!isUiThread) {
        return SHOpenFolderAndSelectItems_Original(pidlFolder, cidl, apidl,
                                                   dwFlags);
    }

    struct ThreadParam {
        LPITEMIDLIST pidlFolder;
        std::vector<LPITEMIDLIST> apidl;
        DWORD dwFlags;
    };

    auto threadParam = std::make_unique<ThreadParam>();

    threadParam->pidlFolder = ILClone(pidlFolder);

    if (cidl) {
        threadParam->apidl.reserve(cidl);
        for (UINT i = 0; i < cidl; i++) {
            threadParam->apidl.push_back(ILClone(apidl[i]));
        }
    }

    threadParam->dwFlags = dwFlags;

    HANDLE thread = CreateThread(
        nullptr, 0,
        [](LPVOID lpParam) WINAPI -> DWORD {
            Wh_Log(L">");

            std::unique_ptr<ThreadParam> threadParam{(ThreadParam*)lpParam};

            CoInitializeEx(nullptr, COINIT_MULTITHREADED);

            SHOpenFolderAndSelectItems_Original(
                threadParam->pidlFolder, threadParam->apidl.size(),
                (LPCITEMIDLIST*)threadParam->apidl.data(),
                threadParam->dwFlags);

            ILFree(threadParam->pidlFolder);
            for (auto pidl : threadParam->apidl) {
                ILFree(pidl);
            }

            CoUninitialize();
            return 0;
        },
        threadParam.release(), 0, nullptr);
    if (thread) {
        CloseHandle(thread);
    }

    return S_OK;
}

HMODULE GetModuleFromAddress(void* address) {
    HMODULE module;
    if (!GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                               GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                           (PCWSTR)address, &module)) {
        return nullptr;
    }

    return module;
}

std::wstring GetModulePath(HMODULE module) {
    if (!module) {
        return L"<unknown>";
    }

    std::wstring path(MAX_PATH, L'\0');
    while (true) {
        DWORD len = GetModuleFileName(module, path.data(), path.size());
        if (len == 0) {
            return L"<unknown>";
        }

        // A result equal to the buffer size means the path was truncated.
        if (len == path.size()) {
            path.resize(len * 2);
            continue;
        }

        path.resize(len);
        return path;
    }
}

// Whether the path is under the Windows directory.
bool IsSystemModulePath(PCWSTR path) {
    WCHAR windowsDir[MAX_PATH];
    UINT len = GetSystemWindowsDirectory(windowsDir, ARRAYSIZE(windowsDir));
    if (len == 0 || len >= ARRAYSIZE(windowsDir)) {
        return false;
    }

    return _wcsnicmp(path, windowsDir, len) == 0 && path[len] == L'\\';
}

// Another hook on top of ours makes its hook function the direct caller, so a
// few frames further up the stack are checked as well. A hook isn't in a system
// module, so the search stops at the first frame in one.
[[clang::noinline]] bool IsHookCallerFromModule(void* retAddress,
                                                PCWSTR moduleName) {
    HMODULE expectedModule = GetModuleHandle(moduleName);
    if (!expectedModule) {
        return false;
    }

    HMODULE callerModule = GetModuleFromAddress(retAddress);
    if (callerModule == expectedModule) {
        return true;
    }

    std::wstring callerPath = GetModulePath(callerModule);
    if (IsSystemModulePath(callerPath.c_str())) {
        Wh_Log(L"Skipping caller %p in module %s, expected %s", retAddress,
               callerPath.c_str(), moduleName);
        return false;
    }

    Wh_Log(L"Tracing caller %p in module %s, expected %s", retAddress,
           callerPath.c_str(), moduleName);

    // The backtrace skips the frames of this function, the hook, and the
    // caller.
    void* frames[4];
    WORD count = CaptureStackBackTrace(3, ARRAYSIZE(frames), frames, nullptr);
    for (WORD i = 0; i < count; i++) {
        HMODULE module = GetModuleFromAddress(frames[i]);
        std::wstring modulePath = GetModulePath(module);
        Wh_Log(L"Frame %u: %p in module %s", i + 1, frames[i],
               modulePath.c_str());
        if (module == expectedModule) {
            return true;
        }

        if (IsSystemModulePath(modulePath.c_str())) {
            return false;
        }
    }

    return false;
}

using PSFormatForDisplayAlloc_t = decltype(&PSFormatForDisplayAlloc);
PSFormatForDisplayAlloc_t PSFormatForDisplayAlloc_Original;
HRESULT WINAPI PSFormatForDisplayAlloc_Hook(const PROPERTYKEY& key,
                                            const PROPVARIANT& propvar,
                                            PROPDESC_FORMAT_FLAGS pdff,
                                            PWSTR* ppszDisplay) {
    auto original = [=]() {
        return PSFormatForDisplayAlloc_Original(key, propvar, pdff,
                                                ppszDisplay);
    };

    if (OnClick::IsSpecialSizeVariant(key, propvar)) {
        PROPDESC_FORMAT_FLAGS pdffSize = pdff;
        if (g_settings.fileSizeUnits == FileSizeUnits::mbGbForLargeFiles) {
            pdffSize &= ~PDFF_ALWAYSKB;
        }

        std::wstring text = OnClick::FormatSpecialValue(
            propvar.uhVal.QuadPart, [&](ULONGLONG size) {
                PROPVARIANT sizeVariant{};
                sizeVariant.vt = VT_UI8;
                sizeVariant.uhVal.QuadPart = size;
                PWSTR sizeText = nullptr;
                std::wstring result;
                if (SUCCEEDED(PSFormatForDisplayAlloc_Original(
                        key, sizeVariant, pdffSize, &sizeText)) &&
                    sizeText) {
                    result = sizeText;
                    CoTaskMemFree(sizeText);
                }
                return result;
            });

        size_t bytes = (text.size() + 1) * sizeof(WCHAR);
        *ppszDisplay = (PWSTR)CoTaskMemAlloc(bytes);
        if (!*ppszDisplay) {
            return E_OUTOFMEMORY;
        }

        memcpy(*ppszDisplay, text.c_str(), bytes);
        return S_OK;
    }

    if (g_settings.fileSizeUnits != FileSizeUnits::mbGbForLargeFiles) {
        return original();
    }

    PROPDESC_FORMAT_FLAGS pdffNew = pdff & ~PDFF_ALWAYSKB;
    if (pdffNew == pdff) {
        return original();
    }

    if (!IsHookCallerFromModule(__builtin_return_address(0),
                                L"explorerframe.dll")) {
        return original();
    }

    Wh_Log(L">");

    return PSFormatForDisplayAlloc_Original(key, propvar, pdffNew, ppszDisplay);
}

using PSFormatForDisplay_t = decltype(&PSFormatForDisplay);
PSFormatForDisplay_t PSFormatForDisplay_Original;
HRESULT WINAPI PSFormatForDisplay_Hook(const PROPERTYKEY& propkey,
                                       const PROPVARIANT& propvar,
                                       PROPDESC_FORMAT_FLAGS pdfFlags,
                                       LPWSTR pwszText,
                                       DWORD cchText) {
    auto original = [=]() {
        return PSFormatForDisplay_Original(propkey, propvar, pdfFlags, pwszText,
                                           cchText);
    };

    if (OnClick::IsSpecialSizeVariant(propkey, propvar) && pwszText &&
        cchText > 0) {
        PROPDESC_FORMAT_FLAGS pdfFlagsSize = pdfFlags;
        if (g_settings.fileSizeUnits == FileSizeUnits::mbGbForLargeFiles) {
            pdfFlagsSize &= ~PDFF_ALWAYSKB;
        }

        std::wstring text = OnClick::FormatSpecialValue(
            propvar.uhVal.QuadPart, [&](ULONGLONG size) {
                PROPVARIANT sizeVariant{};
                sizeVariant.vt = VT_UI8;
                sizeVariant.uhVal.QuadPart = size;
                WCHAR sizeText[64];
                if (FAILED(PSFormatForDisplay_Original(
                        propkey, sizeVariant, pdfFlagsSize, sizeText,
                        ARRAYSIZE(sizeText)))) {
                    return std::wstring();
                }
                return std::wstring(sizeText);
            });

        lstrcpyn(pwszText, text.c_str(), cchText);
        return S_OK;
    }

    if (g_settings.fileSizeUnits != FileSizeUnits::mbGbForLargeFiles) {
        return original();
    }

    PROPDESC_FORMAT_FLAGS pdfFlagsNew = pdfFlags & ~PDFF_ALWAYSKB;
    if (pdfFlagsNew == pdfFlags) {
        return original();
    }

    if (!IsHookCallerFromModule(__builtin_return_address(0), L"shell32.dll")) {
        return original();
    }

    Wh_Log(L">");

    return PSFormatForDisplay_Original(propkey, propvar, pdfFlagsNew, pwszText,
                                       cchText);
}

using PSStrFormatByteSizeW_t = void*(WINAPI*)(ULONGLONG size,
                                              LPWSTR pwszText,
                                              DWORD cchText);
PSStrFormatByteSizeW_t PSStrFormatByteSizeW_Original;
void* WINAPI PSStrFormatByteSizeW_Hook(ULONGLONG size,
                                       LPWSTR pwszText,
                                       DWORD cchText) {
    if (g_settings.calculateFolderSizes == CalculateFolderSizes::onClick &&
        OnClick::IsSpecialValue(size) && pwszText && cchText > 0) {
        void* ret = nullptr;
        std::wstring text =
            OnClick::FormatSpecialValue(size, [&](ULONGLONG partialSize) {
                ret = PSStrFormatByteSizeW_Hook(partialSize, pwszText, cchText);
                return std::wstring(pwszText);
            });
        lstrcpyn(pwszText, text.c_str(), cchText);
        return ret;
    }

    void* ret = PSStrFormatByteSizeW_Original(size, pwszText, cchText);

    if (!g_settings.useIecTerms || !pwszText || cchText == 0) {
        return ret;
    }

    int len = wcslen(pwszText);
    if (len < 2 || pwszText[len - 1] != 'B') {
        return ret;
    }

    WCHAR sizeUnit = pwszText[len - 2];
    if (sizeUnit != 'K' && sizeUnit != 'M' && sizeUnit != 'G' &&
        sizeUnit != 'T' && sizeUnit != 'P' && sizeUnit != 'E') {
        return ret;
    }

    if (cchText >= (size_t)len + 2) {
        pwszText[len - 1] = 'i';
        pwszText[len] = 'B';
        pwszText[len + 1] = '\0';

        Wh_Log(L"Appended 'i' to size unit, new string: %s", pwszText);
    } else {
        Wh_Log(L"Not enough space to append 'i'");
    }

    return ret;
}

using PSStrFormatKBSizeW_t = void*(WINAPI*)(ULONGLONG size,
                                            LPWSTR pwszText,
                                            DWORD cchText);
PSStrFormatKBSizeW_t PSStrFormatKBSizeW_Original;
void* WINAPI PSStrFormatKBSizeW_Hook(ULONGLONG size,
                                     LPWSTR pwszText,
                                     DWORD cchText) {
    if (g_settings.calculateFolderSizes == CalculateFolderSizes::onClick &&
        OnClick::IsSpecialValue(size) && pwszText && cchText > 0) {
        void* ret = nullptr;
        std::wstring text =
            OnClick::FormatSpecialValue(size, [&](ULONGLONG partialSize) {
                ret = PSStrFormatKBSizeW_Hook(partialSize, pwszText, cchText);
                return std::wstring(pwszText);
            });
        lstrcpyn(pwszText, text.c_str(), cchText);
        return ret;
    }

    void* ret = PSStrFormatKBSizeW_Original(size, pwszText, cchText);

    if (!g_settings.useIecTerms || !pwszText || cchText == 0) {
        return ret;
    }

    int len = wcslen(pwszText);
    if (len < 2 || pwszText[len - 2] != 'K' || pwszText[len - 1] != 'B') {
        return ret;
    }

    if (cchText >= (size_t)len + 2) {
        pwszText[len - 1] = 'i';
        pwszText[len] = 'B';
        pwszText[len + 1] = '\0';

        Wh_Log(L"Appended 'i' to size unit, new string: %s", pwszText);
    } else {
        Wh_Log(L"Not enough space to append 'i'");
    }

    return ret;
}

using LoadStringW_t = decltype(&LoadStringW);
LoadStringW_t LoadStringW_Original;
int WINAPI LoadStringW_Hook(HINSTANCE hInstance,
                            UINT uID,
                            LPWSTR lpBuffer,
                            int cchBufferMax) {
    int ret = LoadStringW_Original(hInstance, uID, lpBuffer, cchBufferMax);
    if (!ret || hInstance != g_propsysModule || cchBufferMax == 0) {
        return ret;
    }

    // Check if the string matches the regex: "%s( |\u00A0)?[KMGTPE]B".
    PWSTR p = lpBuffer;
    if (*p++ != '%' || *p++ != 's') {
        return ret;
    }

    // Skip space or non-breaking space.
    if (*p == ' ' || *p == L'\u00A0') {
        p++;
    }

    if (*p != 'K' && *p != 'M' && *p != 'G' && *p != 'T' && *p != 'P' &&
        *p != 'E') {
        return ret;
    }
    p++;

    if (*p++ != 'B' || *p != '\0') {
        return ret;
    }

    Wh_Log(L"> Overriding string %u: %s", uID, lpBuffer);

    size_t stringLen = p - lpBuffer;

    if ((size_t)cchBufferMax >= stringLen + 2) {
        p[-1] = 'i';
        p[0] = 'B';
        p[1] = '\0';
        stringLen++;

        Wh_Log(L"Appended 'i' to size unit, new string: %s", lpBuffer);
    } else {
        Wh_Log(L"Not enough space to append 'i'");
    }

    return stringLen;
}

bool HookWindowsStorageSymbols() {
    HMODULE windowsStorageModule = LoadLibraryEx(
        L"windows.storage.dll", nullptr, LOAD_LIBRARY_SEARCH_SYSTEM32);
    if (!windowsStorageModule) {
        Wh_Log(L"Failed to load windows.storage.dll");
        return false;
    }

    // windows.storage.dll
    WindhawkUtils::SYMBOL_HOOK folderSizesHooks[] = {
        {
            {
#ifdef _WIN64
                LR"(protected: static long __cdecl CFSFolder::_GetSize(class CFSFolder *,struct _ITEMID_CHILD const __unaligned *,struct IDFOLDER const __unaligned *,struct tagPROPVARIANT *))",
#else
                LR"(protected: static long __stdcall CFSFolder::_GetSize(class CFSFolder *,struct _ITEMID_CHILD const *,struct IDFOLDER const *,struct tagPROPVARIANT *))",
#endif
            },
            &CFSFolder__GetSize_Original,
            CFSFolder__GetSize_Hook,
        },
        {
            {
#ifdef _WIN64
                LR"(public: long __cdecl CRecursiveFolderOperation::Prepare(void))",
#else
                LR"(public: long __thiscall CRecursiveFolderOperation::Prepare(void))",
#endif
            },
            &CRecursiveFolderOperation_Prepare_Original,
            CRecursiveFolderOperation_Prepare_Hook,
        },
        {
            {
#ifdef _WIN64
                LR"(public: virtual long __cdecl CRecursiveFolderOperation::Do(void))",
#else
                LR"(public: virtual long __thiscall CRecursiveFolderOperation::Do(void))",
#endif
            },
            &CRecursiveFolderOperation_Do_Original,
            CRecursiveFolderOperation_Do_Hook,
        },
        {
            {
#ifdef _WIN64
                LR"(public: virtual long __cdecl CDefCollection::Item_GetValue(struct tagITEMKEY const *,enum VALUE_ACCESS_MODE,struct _tagpropertykey const &,struct tagPROPVARIANT *,enum VALUE_STATE *))",
#else
                LR"(public: virtual long __stdcall CDefCollection::Item_GetValue(struct tagITEMKEY const *,enum VALUE_ACCESS_MODE,struct _tagpropertykey const &,struct tagPROPVARIANT *,enum VALUE_STATE *))",
#endif
            },
            &CDefCollection_Item_GetValue_Original,
            CDefCollection_Item_GetValue_Hook,
            true,
        },
        {
            {
#ifdef _WIN64
                LR"(private: long __cdecl CDefCollection::_GetItemProperty(struct IItemStore *,struct tagITEMKEY const *,enum GIPTYPE,struct _tagpropertykey const &,int *,struct tagPROPVARIANT *))",
#else
                LR"(private: long __thiscall CDefCollection::_GetItemProperty(struct IItemStore *,struct tagITEMKEY const *,enum GIPTYPE,struct _tagpropertykey const &,int *,struct tagPROPVARIANT *))",
#endif
            },
            &CDefCollection__GetItemProperty_Original,
            CDefCollection__GetItemProperty_Hook,
            true,
        },
        {
            {
#ifdef _WIN64
                LR"(public: virtual long __cdecl CFSFolder::MapColumnToSCID(unsigned int,struct _tagpropertykey *))",
#else
                LR"(public: virtual long __stdcall CFSFolder::MapColumnToSCID(unsigned int,struct _tagpropertykey *))",
#endif
            },
            &CFSFolder_MapColumnToSCID_Original,
        },
        {
            {
#ifdef _WIN64
                LR"(public: virtual long __cdecl CFSFolder::GetDetailsEx(struct _ITEMID_CHILD const __unaligned *,struct _tagpropertykey const *,struct tagVARIANT *))",
#else
                LR"(public: virtual long __stdcall CFSFolder::GetDetailsEx(struct _ITEMID_CHILD const *,struct _tagpropertykey const *,struct tagVARIANT *))",
#endif
            },
            &CFSFolder_GetDetailsEx_Original,
        },
        {
            {
#ifdef _WIN64
                LR"(public: virtual long __cdecl CFSFolder::CompareIDs(__int64,struct _ITEMIDLIST_RELATIVE const __unaligned *,struct _ITEMIDLIST_RELATIVE const __unaligned *))",
#else
                LR"(public: virtual long __stdcall CFSFolder::CompareIDs(long,struct _ITEMIDLIST_RELATIVE const *,struct _ITEMIDLIST_RELATIVE const *))",
#endif
            },
            &CFSFolder_CompareIDs_Original,
            CFSFolder_CompareIDs_Hook,
        },
    };

    // windows.storage.dll
    WindhawkUtils::SYMBOL_HOOK alwaysKbHooks[] = {
        {
            {
#ifdef _WIN64
                LR"(public: virtual long __cdecl CFSFolder::GetFormatForDisplayFlags(struct _tagpropertykey const &,enum PROPDESC_FORMAT_FLAGS *))",
#else
                LR"(public: virtual long __stdcall CFSFolder::GetFormatForDisplayFlags(struct _tagpropertykey const &,enum PROPDESC_FORMAT_FLAGS *))",
#endif
            },
            &CFSFolder_GetFormatForDisplayFlags_Original,
            CFSFolder_GetFormatForDisplayFlags_Hook,
            true,
        },
    };

    // Alias for the extract_mod_symbols.py script.
    using COMBINED_SH = WindhawkUtils::SYMBOL_HOOK;
    COMBINED_SH allHooks[  //
        ARRAYSIZE(folderSizesHooks) + ARRAYSIZE(alwaysKbHooks)];
    int index = 0;

    if (g_settings.calculateFolderSizes != CalculateFolderSizes::disabled) {
        for (auto& hook : folderSizesHooks) {
            allHooks[index++] = std::move(hook);
        }
    }

    if (g_settings.fileSizeUnits == FileSizeUnits::alwaysKb) {
        for (auto& hook : alwaysKbHooks) {
            allHooks[index++] = std::move(hook);
        }
    }

    return HookSymbols(windowsStorageModule, allHooks, index);
}

// A workaround for https://github.com/mstorsjo/llvm-mingw/issues/459.
// Separate mod implementation:
// https://gist.github.com/m417z/f0cdf071868a6f31210e84dd0d444055.
// The workaround is no longer needed for Windhawk v1.6 and newer.
#if __has_include(<cxxabi.h>)
#include <cxxabi.h>
#endif
#include <locale.h>
namespace ProcessShutdownMessageBoxFix {

using _errno_t = decltype(&_errno);

WCHAR errorMsg[1025];
void** g_ppSetlocale;
HMODULE g_msvcrtModule;
_errno_t g_msvcrtErrno;
bool g_msvcrtSetLocaleIsPatched;

void** FindImportPtr(HMODULE hFindInModule,
                     PCSTR pModuleName,
                     PCSTR pImportName) {
    IMAGE_DOS_HEADER* pDosHeader;
    IMAGE_NT_HEADERS* pNtHeader;
    ULONG_PTR ImageBase;
    IMAGE_IMPORT_DESCRIPTOR* pImportDescriptor;
    ULONG_PTR* pOriginalFirstThunk;
    ULONG_PTR* pFirstThunk;
    ULONG_PTR ImageImportByName;

    // Init
    pDosHeader = (IMAGE_DOS_HEADER*)hFindInModule;
    pNtHeader = (IMAGE_NT_HEADERS*)((char*)pDosHeader + pDosHeader->e_lfanew);

    if (!pNtHeader->OptionalHeader.DataDirectory[1].VirtualAddress) {
        return nullptr;
    }

    ImageBase = (ULONG_PTR)hFindInModule;
    pImportDescriptor =
        (IMAGE_IMPORT_DESCRIPTOR*)(ImageBase +
                                   pNtHeader->OptionalHeader.DataDirectory[1]
                                       .VirtualAddress);

    // Search!
    while (pImportDescriptor->OriginalFirstThunk) {
        if (lstrcmpiA((char*)(ImageBase + pImportDescriptor->Name),
                      pModuleName) == 0) {
            pOriginalFirstThunk =
                (ULONG_PTR*)(ImageBase + pImportDescriptor->OriginalFirstThunk);
            ImageImportByName = *pOriginalFirstThunk;

            pFirstThunk =
                (ULONG_PTR*)(ImageBase + pImportDescriptor->FirstThunk);

            while (ImageImportByName) {
                if (!(ImageImportByName & IMAGE_ORDINAL_FLAG)) {
                    if ((ULONG_PTR)pImportName & ~0xFFFF) {
                        ImageImportByName += sizeof(WORD);

                        if (lstrcmpA((char*)(ImageBase + ImageImportByName),
                                     pImportName) == 0) {
                            return (void**)pFirstThunk;
                        }
                    }
                } else {
                    if (((ULONG_PTR)pImportName & ~0xFFFF) == 0) {
                        if ((ImageImportByName & 0xFFFF) ==
                            (ULONG_PTR)pImportName) {
                            return (void**)pFirstThunk;
                        }
                    }
                }

                pOriginalFirstThunk++;
                ImageImportByName = *pOriginalFirstThunk;

                pFirstThunk++;
            }
        }

        pImportDescriptor++;
    }

    return nullptr;
}

using SetLocale_t = char*(__cdecl*)(int category, const char* locale);
SetLocale_t SetLocale_Original;
char* __cdecl SetLocale_Wrapper(int category, const char* locale) {
    // A workaround for https://github.com/mstorsjo/llvm-mingw/issues/459.
    errno_t* err = g_msvcrtErrno();
    HMODULE module;
    if (GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                              GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                          (PCWSTR)err, &module) &&
        module == g_msvcrtModule) {
        // Getting a process-wide errno from the module section instead of the
        // thread errno from the heap means we have no PTD (Per-thread data) and
        // setlocale will fail, likely with a message box and abort. Return NULL
        // instead to let the caller handle it gracefully.
        // Wh_Log(L"Returning NULL for setlocale");
        return nullptr;
    }

    return SetLocale_Original(category, locale);
}

bool Init(HMODULE module) {
    // Make sure the functions are in the import table.
    void* p;
    InterlockedExchangePointer(&p, (void*)__cxxabiv1::__cxa_throw);
    InterlockedExchangePointer(&p, (void*)setlocale);

    void** ppCxaThrow = FindImportPtr(module, "libc++.dll", "__cxa_throw");
    if (!ppCxaThrow) {
        return false;
    }

    void** ppSetlocale = FindImportPtr(module, "msvcrt.dll", "setlocale");
    if (!ppSetlocale) {
        wsprintf(errorMsg, L"No setlocale");
        return false;
    }

    HMODULE libcppModule;
    if (!GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                               GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                           (PCWSTR)*ppCxaThrow, &libcppModule)) {
        wsprintf(errorMsg, L"No libcpp module");
        return false;
    }

    if (!GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                               GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                           (PCWSTR)*ppSetlocale, &g_msvcrtModule)) {
        wsprintf(errorMsg, L"No msvcrt module");
        return false;
    }

    g_ppSetlocale = FindImportPtr(libcppModule, "msvcrt.dll", "setlocale");
    if (!g_ppSetlocale) {
        wsprintf(errorMsg, L"No setlocale for libc++.dll");
        return false;
    }

    HMODULE msvcrtModuleForLibcpp;
    if (!GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
                               GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
                           (PCWSTR)*g_ppSetlocale, &msvcrtModuleForLibcpp)) {
        wsprintf(errorMsg, L"No msvcrt module for libc++.dll");
        return false;
    }

    if (msvcrtModuleForLibcpp != g_msvcrtModule) {
        wsprintf(errorMsg, L"Bad msvcrt module, already patched? %p!=%p",
                 msvcrtModuleForLibcpp, g_msvcrtModule);
        return false;
    }

    g_msvcrtErrno = (_errno_t)GetProcAddress(msvcrtModuleForLibcpp, "_errno");
    if (!g_msvcrtErrno) {
        wsprintf(errorMsg, L"No _errno");
        return false;
    }

    DWORD dwOldProtect;
    if (!VirtualProtect(g_ppSetlocale, sizeof(*g_ppSetlocale), PAGE_READWRITE,
                        &dwOldProtect)) {
        wsprintf(errorMsg, L"VirtualProtect failed");
        return false;
    }

    SetLocale_Original = (SetLocale_t)*g_ppSetlocale;
    *g_ppSetlocale = (void*)SetLocale_Wrapper;
    VirtualProtect(g_ppSetlocale, sizeof(*g_ppSetlocale), dwOldProtect,
                   &dwOldProtect);

    g_msvcrtSetLocaleIsPatched = true;
    return true;
}

void LogErrorIfAny() {
    if (*errorMsg) {
        Wh_Log(L"%s", errorMsg);
    }
}

void Uninit() {
    if (!g_msvcrtSetLocaleIsPatched) {
        return;
    }

    DWORD dwOldProtect;
    VirtualProtect(g_ppSetlocale, sizeof(*g_ppSetlocale), PAGE_READWRITE,
                   &dwOldProtect);
    *g_ppSetlocale = (void*)SetLocale_Original;
    VirtualProtect(g_ppSetlocale, sizeof(*g_ppSetlocale), dwOldProtect,
                   &dwOldProtect);
}

}  // namespace ProcessShutdownMessageBoxFix

BOOL WINAPI DllMain(HINSTANCE hinstDLL, DWORD fdwReason, LPVOID lpReserved) {
    switch (fdwReason) {
        case DLL_PROCESS_ATTACH:
            ProcessShutdownMessageBoxFix::Init(hinstDLL);
            break;

        case DLL_THREAD_ATTACH:
        case DLL_THREAD_DETACH:
            break;

        case DLL_PROCESS_DETACH:
            // Do not do cleanup if process termination scenario.
            if (lpReserved) {
                break;
            }

            ProcessShutdownMessageBoxFix::Uninit();
            break;
    }

    return TRUE;
}

void LoadSettings() {
    PCWSTR calculateFolderSizes = Wh_GetStringSetting(L"calculateFolderSizes");
    g_settings.calculateFolderSizes = CalculateFolderSizes::disabled;
    if (wcscmp(calculateFolderSizes, L"everything") == 0) {
        g_settings.calculateFolderSizes = CalculateFolderSizes::everything;
    } else if (wcscmp(calculateFolderSizes, L"withShiftKey") == 0) {
        g_settings.calculateFolderSizes = CalculateFolderSizes::withShiftKey;
    } else if (wcscmp(calculateFolderSizes, L"always") == 0) {
        g_settings.calculateFolderSizes = CalculateFolderSizes::always;
    } else if (wcscmp(calculateFolderSizes, L"onClick") == 0) {
        g_settings.calculateFolderSizes = CalculateFolderSizes::onClick;
    }
    Wh_FreeStringSetting(calculateFolderSizes);

    PCWSTR onClickIcon = Wh_GetStringSetting(L"onClickIcon");
    g_settings.onClickIcon = *onClickIcon ? onClickIcon : L"↻";
    Wh_FreeStringSetting(onClickIcon);

    g_settings.sortSizesMixFolders = Wh_GetIntSetting(L"sortSizesMixFolders");

    PCWSTR fileSizeUnits = Wh_GetStringSetting(L"disableKbOnlySizes");
    g_settings.fileSizeUnits = FileSizeUnits::windowsDefault;
    if (wcscmp(fileSizeUnits, L"1") == 0) {
        g_settings.fileSizeUnits = FileSizeUnits::mbGbForLargeFiles;
    } else if (wcscmp(fileSizeUnits, L"alwaysKb") == 0) {
        g_settings.fileSizeUnits = FileSizeUnits::alwaysKb;
    }
    Wh_FreeStringSetting(fileSizeUnits);

    g_settings.useIecTerms = Wh_GetIntSetting(L"useIecTerms");
}

BOOL Wh_ModInit() {
    Wh_Log(L">");

    ProcessShutdownMessageBoxFix::LogErrorIfAny();

    LoadSettings();

    if (g_settings.calculateFolderSizes != CalculateFolderSizes::disabled ||
        g_settings.fileSizeUnits == FileSizeUnits::alwaysKb) {
        if (!HookWindowsStorageSymbols()) {
            Wh_Log(L"Failed hooking Windows Storage symbols");
            return false;
        }
    }

    if (g_settings.calculateFolderSizes != CalculateFolderSizes::disabled) {
        HMODULE kernelBaseModule = GetModuleHandle(L"kernelbase.dll");
        if (kernelBaseModule) {
            auto pRegQueryValueExW = (RegQueryValueExW_t)GetProcAddress(
                kernelBaseModule, "RegQueryValueExW");
            if (pRegQueryValueExW) {
                WindhawkUtils::SetFunctionHook(pRegQueryValueExW,
                                               RegQueryValueExW_Hook,
                                               &RegQueryValueExW_Original);
            }
        }
    }

    if (g_settings.calculateFolderSizes == CalculateFolderSizes::everything) {
        bool isEverything = false;
        WCHAR moduleFilePath[MAX_PATH];
        switch (GetModuleFileName(nullptr, moduleFilePath,
                                  ARRAYSIZE(moduleFilePath))) {
            case 0:
            case ARRAYSIZE(moduleFilePath):
                Wh_Log(L"GetModuleFileName failed");
                break;

            default:
                if (PCWSTR moduleFileName = wcsrchr(moduleFilePath, L'\\')) {
                    moduleFileName++;
                    if (_wcsicmp(moduleFileName, L"Everything.exe") == 0 ||
                        _wcsicmp(moduleFileName, L"Everything64.exe") == 0) {
                        isEverything = true;
                    }
                } else {
                    Wh_Log(L"GetModuleFileName returned an unsupported path");
                }
                break;
        }

        if (isEverything) {
            g_isEverything = true;

            WindhawkUtils::SetFunctionHook(
                SHOpenFolderAndSelectItems, SHOpenFolderAndSelectItems_Hook,
                &SHOpenFolderAndSelectItems_Original);
        }
    }

    bool onClick =
        g_settings.calculateFolderSizes == CalculateFolderSizes::onClick;

    if (onClick) {
        OnClick::Init();
    }

    if (g_settings.fileSizeUnits == FileSizeUnits::mbGbForLargeFiles ||
        onClick) {
        WindhawkUtils::SetFunctionHook(PSFormatForDisplayAlloc,
                                       PSFormatForDisplayAlloc_Hook,
                                       &PSFormatForDisplayAlloc_Original);

        // Used by older file dialogs, for example Regedit's export dialog.
        WindhawkUtils::SetFunctionHook(PSFormatForDisplay,
                                       PSFormatForDisplay_Hook,
                                       &PSFormatForDisplay_Original);
    }

    if (g_settings.useIecTerms || onClick) {
        HMODULE propsysModule = GetModuleHandle(L"propsys.dll");
        if (!propsysModule) {
            Wh_Log(L"Failed getting propsys.dll");
            return FALSE;
        }

        auto pPSStrFormatByteSizeW =
            (PSStrFormatByteSizeW_t)GetProcAddress(propsysModule, (PCSTR)421);
        WindhawkUtils::SetFunctionHook(pPSStrFormatByteSizeW,
                                       PSStrFormatByteSizeW_Hook,
                                       &PSStrFormatByteSizeW_Original);

        auto pPSStrFormatKBSizeW =
            (PSStrFormatKBSizeW_t)GetProcAddress(propsysModule, (PCSTR)422);
        WindhawkUtils::SetFunctionHook(pPSStrFormatKBSizeW,
                                       PSStrFormatKBSizeW_Hook,
                                       &PSStrFormatKBSizeW_Original);
    }

    if (g_settings.useIecTerms) {
        g_propsysModule = GetModuleHandle(L"propsys.dll");

        HMODULE kernelBaseModule = GetModuleHandle(L"kernelbase.dll");
        HMODULE kernel32Module = GetModuleHandle(L"kernel32.dll");

        auto setKernelFunctionHook = [kernelBaseModule, kernel32Module](
                                         PCSTR targetName, void* hookFunction,
                                         void** originalFunction) {
            void* targetFunction =
                (void*)GetProcAddress(kernelBaseModule, targetName);
            if (!targetFunction) {
                targetFunction =
                    (void*)GetProcAddress(kernel32Module, targetName);
                if (!targetFunction) {
                    return FALSE;
                }
            }

            return Wh_SetFunctionHook(targetFunction, hookFunction,
                                      originalFunction);
        };

        setKernelFunctionHook("LoadStringW", (void*)LoadStringW_Hook,
                              (void**)&LoadStringW_Original);
    }

    return TRUE;
}

void Wh_ModAfterInit() {
    Wh_Log(L">");

    if (g_settings.calculateFolderSizes == CalculateFolderSizes::onClick) {
        OnClick::HookExistingWindows();
    }
}

void Wh_ModUninit() {
    Wh_Log(L">");

    if (g_settings.calculateFolderSizes == CalculateFolderSizes::onClick) {
        OnClick::Uninit();
    }

    while (g_hookRefCount > 0) {
        Sleep(200);
    }

    if (HANDLE thread = g_everything4Wh_Thread.exchange(nullptr)) {
        PostThreadMessage(GetThreadId(thread), WM_APP, 0, 0);
        WaitForSingleObject(thread, INFINITE);
        CloseHandle(thread);
    }
}

BOOL Wh_ModSettingsChanged(BOOL* bReload) {
    Wh_Log(L">");
    *bReload = TRUE;
    return TRUE;
}
