// Copyright 2026-2027 肖其顿 (XIAO QI DUN)
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
// http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.

//go:build windows

package font

import (
	"math"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"syscall"
	"unsafe"
)

// Windows注册表字体查询所需常量
const (
	winRegSZ           = 1
	winRegExpandSZ     = 2
	winKeyRead         = 0x20019
	winErrNoMore       = 259
	winErrMoreData     = 234
	winMaxRegNameChars = 16384
	winMaxRegDataBytes = 64 << 10
	winHKCU            = syscall.Handle(0x80000001)
	winHKLM            = syscall.Handle(0x80000002)
	winFontsSubKey     = `SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts`
)

// Windows系统DLL、注册表及可重置系统字体索引缓存变量
var (
	modAdvapi32                   = syscall.NewLazyDLL("advapi32.dll")
	procRegOpenKeyExW             = modAdvapi32.NewProc("RegOpenKeyExW")
	procRegEnumValueW             = modAdvapi32.NewProc("RegEnumValueW")
	procRegCloseKey               = modAdvapi32.NewProc("RegCloseKey")
	modKernel32                   = syscall.NewLazyDLL("kernel32.dll")
	procExpandEnvironmentStringsW = modKernel32.NewProc("ExpandEnvironmentStringsW")
	systemFontRefsMu              sync.RWMutex
	systemFontRefsCache           []systemFontRef
	systemFontRefsLoaded          bool
)

// getSystemFontRefs 按需读取Windows字体注册表建立可重置的轻量名称到路径索引，不打开字体文件
// 返回: []systemFontRef 系统字体轻量索引列表
func getSystemFontRefs() []systemFontRef {
	systemFontRefsMu.RLock()
	if systemFontRefsLoaded {
		refs := systemFontRefsCache
		systemFontRefsMu.RUnlock()
		return refs
	}
	systemFontRefsMu.RUnlock()
	systemFontRefsMu.Lock()
	defer systemFontRefsMu.Unlock()
	if systemFontRefsLoaded {
		return systemFontRefsCache
	}
	win := os.Getenv("WINDIR")
	if win == "" {
		win = `C:\Windows`
	}
	sysDir := filepath.Join(win, "Fonts")
	userDir := ""
	if local := os.Getenv("LOCALAPPDATA"); local != "" {
		userDir = filepath.Join(local, "Microsoft", "Windows", "Fonts")
	}
	seen := make(map[string]bool)
	var refs []systemFontRef
	refs = appendWindowsRegFonts(refs, seen, winHKLM, sysDir)
	if userDir != "" {
		refs = appendWindowsRegFonts(refs, seen, winHKCU, userDir)
	}
	systemFontRefsCache = refs
	systemFontRefsLoaded = true
	return refs
}

// resetSystemFontRefs 清空Windows字体注册表轻量索引缓存以支持重新扫描
func resetSystemFontRefs() {
	systemFontRefsMu.Lock()
	systemFontRefsCache = nil
	systemFontRefsLoaded = false
	systemFontRefsMu.Unlock()
}

// appendWindowsRegFonts 枚举指定注册表根键下的Fonts表项并追加到轻量索引
// 入参: dst 目标字体索引切片, seen 已去重小写文件路径集合, root 注册表根键句柄, defaultDir 相对路径补全的默认字体目录
// 返回: []systemFontRef 追加后的字体索引切片
func appendWindowsRegFonts(dst []systemFontRef, seen map[string]bool, root syscall.Handle, defaultDir string) []systemFontRef {
	subKey, err := syscall.UTF16PtrFromString(winFontsSubKey)
	if err != nil {
		return dst
	}
	var key syscall.Handle
	ret, _, _ := procRegOpenKeyExW.Call(uintptr(root), uintptr(unsafe.Pointer(subKey)), 0, winKeyRead, uintptr(unsafe.Pointer(&key)))
	if ret != 0 {
		return dst
	}
	defer procRegCloseKey.Call(uintptr(key))
	return appendWindowsRegFontsWith(dst, seen, defaultDir, func(index uint32, nameBuf []uint16, dataBuf []byte) (uint32, uint32, uint32, uintptr) {
		nameLen := uint32(len(nameBuf))
		dataLen := uint32(len(dataBuf))
		var valType uint32
		r, _, _ := procRegEnumValueW.Call(
			uintptr(key),
			uintptr(index),
			uintptr(unsafe.Pointer(&nameBuf[0])),
			uintptr(unsafe.Pointer(&nameLen)),
			0,
			uintptr(unsafe.Pointer(&valType)),
			uintptr(unsafe.Pointer(&dataBuf[0])),
			uintptr(unsafe.Pointer(&dataLen)),
		)
		return nameLen, valType, dataLen, r
	})
}

// appendWindowsRegFontsWith 通过可注入枚举回调读取注册表字体值，支持翻倍扩容并遇键级持久错误立即退出
// 入参: dst 目标字体索引切片, seen 已去重小写文件路径集合, defaultDir 相对路径补全的默认字体目录, enumFn 注册表值枚举回调
// 返回: []systemFontRef 追加后的字体索引切片
func appendWindowsRegFontsWith(
	dst []systemFontRef,
	seen map[string]bool,
	defaultDir string,
	enumFn func(index uint32, nameBuf []uint16, dataBuf []byte) (nameLen uint32, valType uint32, dataLen uint32, ret uintptr),
) []systemFontRef {
	nameBuf := make([]uint16, 256)
	dataBuf := make([]byte, 512)
	for idx := uint64(0); idx <= math.MaxUint32; idx++ {
		index := uint32(idx)
		var nameLen, valType, dataLen uint32
		var r uintptr
		for {
			nameLen, valType, dataLen, r = enumFn(index, nameBuf, dataBuf)
			if r != winErrMoreData {
				break
			}
			grew := false
			if needData := int(dataLen) + 2; needData > len(dataBuf) {
				if needData > winMaxRegDataBytes {
					break
				}
				newCap := len(dataBuf) * 2
				if newCap < needData {
					newCap = needData
				}
				if newCap > winMaxRegDataBytes {
					newCap = winMaxRegDataBytes
				}
				dataBuf = make([]byte, newCap)
				grew = true
			}
			if !grew || int(nameLen)+1 >= len(nameBuf) {
				if len(nameBuf) < winMaxRegNameChars {
					newCap := len(nameBuf) * 2
					if newCap > winMaxRegNameChars {
						newCap = winMaxRegNameChars
					}
					nameBuf = make([]uint16, newCap)
					grew = true
				}
			}
			if !grew {
				break
			}
		}
		if r == winErrNoMore {
			break
		}
		if r == winErrMoreData {
			continue
		}
		if r != 0 {
			break
		}
		if (valType != winRegSZ && valType != winRegExpandSZ) || dataLen < 2 {
			continue
		}
		if int(nameLen) > len(nameBuf) {
			nameLen = uint32(len(nameBuf))
		}
		if int(dataLen) > len(dataBuf) {
			dataLen = uint32(len(dataBuf))
		}
		displayName := syscall.UTF16ToString(nameBuf[:nameLen])
		u16Len := int(dataLen / 2)
		rawVal := syscall.UTF16ToString(unsafe.Slice((*uint16)(unsafe.Pointer(&dataBuf[0])), u16Len))
		rawVal = strings.TrimSpace(rawVal)
		if valType == winRegExpandSZ {
			rawVal = strings.TrimSpace(expandWindowsEnv(rawVal))
		}
		if rawVal == "" {
			continue
		}
		fullPath := rawVal
		if !filepath.IsAbs(fullPath) {
			fullPath = filepath.Join(defaultDir, fullPath)
		}
		if !isFontFileName(fullPath) {
			continue
		}
		keyPath := strings.ToLower(fullPath)
		if seen[keyPath] {
			continue
		}
		seen[keyPath] = true
		dst = append(dst, makeSystemFontRef(displayName, fullPath))
	}
	return dst
}

// expandWindowsEnv 展开Windows注册表REG_EXPAND_SZ中的环境变量占位符
// 入参: raw 含环境变量占位符的原始路径字符串
// 返回: string 展开后的路径字符串
func expandWindowsEnv(raw string) string {
	if !strings.ContainsRune(raw, '%') {
		return raw
	}
	src, err := syscall.UTF16PtrFromString(raw)
	if err != nil {
		return raw
	}
	buf := make([]uint16, len(raw)+128)
	n, _, _ := procExpandEnvironmentStringsW.Call(uintptr(unsafe.Pointer(src)), uintptr(unsafe.Pointer(&buf[0])), uintptr(len(buf)))
	if n == 0 {
		return raw
	}
	if int(n) > len(buf) {
		buf = make([]uint16, n)
		n, _, _ = procExpandEnvironmentStringsW.Call(uintptr(unsafe.Pointer(src)), uintptr(unsafe.Pointer(&buf[0])), uintptr(len(buf)))
		if n == 0 || int(n) > len(buf) {
			return raw
		}
	}
	return syscall.UTF16ToString(buf[:n])
}

// makeSystemFontRef 从Windows注册表显示名与文件路径构造轻量匹配索引项
// 入参: displayName 注册表字体显示名称, fullPath 字体文件绝对路径
// 返回: systemFontRef 轻量系统字体索引项
func makeSystemFontRef(displayName, fullPath string) systemFontRef {
	clean := displayName
	if idx := strings.LastIndexByte(clean, '('); idx > 0 && strings.HasSuffix(strings.TrimSpace(clean), ")") {
		clean = strings.TrimSpace(clean[:idx])
	}
	baseLower := strings.ToLower(filepath.Base(fullPath))
	seenNorm := make(map[string]bool)
	seenBase := make(map[string]bool)
	var norms, bases []string
	add := func(s string) {
		n := normalizeFontName(s)
		if n != "" && !seenNorm[n] {
			seenNorm[n] = true
			norms = append(norms, n)
			bn := stripStyleSuffixes(n)
			if bn != "" && !seenBase[bn] {
				seenBase[bn] = true
				bases = append(bases, bn)
			}
		}
	}
	for _, part := range strings.Split(clean, "&") {
		add(part)
	}
	add(strings.TrimSuffix(baseLower, filepath.Ext(baseLower)))
	return systemFontRef{
		path:      fullPath,
		baseLower: baseLower,
		normNames: norms,
		baseNames: bases,
	}
}
