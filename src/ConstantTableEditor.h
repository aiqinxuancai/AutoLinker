#pragma once

#include <string>
#include <vector>

#include "EideInternalTextBridge.h"

namespace ConstantTableEditor {

// 行顺序对应 IDE 数据行，长文本保存原始正文，普通值保存易语言表达式。
struct Row {
	std::string name;
	std::string value;
	std::string comment;
	bool isPublic = false;
	bool longText = false;
	bool placeholder = false;

	bool operator==(const Row&) const = default;
};

using Table = std::vector<Row>;

// 读取已打开的常量表，保留空名行及文本原值。
bool Read(Table& rows, std::string& trace, std::string& error);

// 刷新镜像时只读 IDE 内存，不切换页面和选区。
bool TryReadMirrorSource(std::string& code);

// 实时页、镜像和快照共用同一份源码，长文本转义为单行并保留正文。
std::string Source(const Table& rows);

// 校验编辑基线并在当前表内执行差异，失败时核对回滚结果。
bool Write(const Table& live, const std::string& baseCode, const std::string& newCode,
	e571::NativeRealPageAccessResult& result, std::string& error);

} // namespace ConstantTableEditor
