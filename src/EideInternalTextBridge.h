#pragma once

#include <cstddef>
#include <cstdint>
#include <memory>
#include <string>
#include <vector>

namespace e571 {

// 临时保存当前常量表的原生数据，避免文本回滚丢失长文本和空行。
class ConstResourceBackup {
public:
	ConstResourceBackup();
	~ConstResourceBackup();
	ConstResourceBackup(const ConstResourceBackup&) = delete;
	ConstResourceBackup& operator=(const ConstResourceBackup&) = delete;

	// 只在原编辑器仍是当前常量页时恢复。
	bool Capture(std::string& trace);
	bool Restore(std::string& trace);

private:
	struct Snapshot;
	std::unique_ptr<Snapshot> snapshot_;
};

// 真实源码整页读写结果。
struct NativeRealPageAccessResult {
	bool ok = false;
	std::uintptr_t editorObject = 0;
	bool usedClipboardEmulation = false;
	bool capturedCustomFormat = false;
	bool rollbackAttempted = false;
	bool rollbackSucceeded = false;
	size_t textBytes = 0;
	std::string pageCode;
	std::string trace;
};

// 当前活动页编辑器对象解析结果。
struct ActiveEditorObjectInfo {
	bool ok = false;
	std::uintptr_t rawEditorObject = 0;
	std::uintptr_t innerEditorObject = 0;
	unsigned int pageType = 0;
	std::string trace;
};

// 内部 thiscall 命令抓取规格。
struct InternalThiscallCommandSpec {
	std::uintptr_t targetObject = 0;
	std::uintptr_t functionAddress = 0;
	std::uintptr_t arg1 = 0;
	std::uintptr_t arg2 = 0;
	std::uintptr_t arg3 = 0;
	std::uintptr_t arg4 = 0;
};

// 按编辑器对象读取真实整页源码。
bool GetRealPageCodeByEditorObject(
	std::uintptr_t editorObject,
	std::uintptr_t moduleBase,
	std::string* outCode,
	NativeRealPageAccessResult* outResult = nullptr);

// 按程序树页数据读取真实整页源码。
bool GetRealPageCodeByProgramTreeItemData(
	unsigned int itemData,
	std::uintptr_t moduleBase,
	std::string* outCode,
	NativeRealPageAccessResult* outResult = nullptr);

// 按程序树页数据切换到对应页面。
bool OpenProgramTreeItemPageByData(
	unsigned int itemData,
	std::string* outTrace = nullptr);

// 从程序树激活一个普通代码页，用于需要当前活动编辑器对象的内部操作预热。
bool ActivateFirstCodeProgramTreePage(std::string* outTrace = nullptr);

// 按编辑器对象整页覆盖真实源码。
bool ReplaceRealPageCodeByEditorObject(
	std::uintptr_t editorObject,
	std::uintptr_t moduleBase,
	const std::string& newPageCode,
	const std::string* rollbackPageCode,
	NativeRealPageAccessResult* outResult = nullptr);

// 按程序树页数据整页覆盖真实源码。
bool ReplaceRealPageCodeByProgramTreeItemData(
	unsigned int itemData,
	std::uintptr_t moduleBase,
	const std::string& newPageCode,
	const std::string* rollbackPageCode,
	NativeRealPageAccessResult* outResult = nullptr);

// 解析当前活动代码页的编辑器对象。
bool ResolveCurrentActiveEditorObject(
	std::uintptr_t moduleBase,
	ActiveEditorObjectInfo* outInfo);

// 常量表的原始记录。文本保留数据中的引号和换行，其他类型使用 IDE 的源码格式。
struct ConstResourceRecord {
	std::string name;
	std::string comment;
	std::string text;
	bool isPublic = false;
	bool isLongText = false;
	bool isText = false;
};

// 按编辑器行号枚举已验证的 5.95 资源表，包含空名分隔行。
bool TryReadConstResourceRecords(std::vector<ConstResourceRecord>& records,
	std::string& formattedCode, bool allowInactive);

// 执行内部 thiscall 命令并抓取写入自定义剪贴板格式的二进制。
bool CaptureCustomClipboardPayloadByThiscall(
	const InternalThiscallCommandSpec& spec,
	std::vector<unsigned char>& outBytes,
	std::string* outTrace = nullptr);

}  // namespace e571
