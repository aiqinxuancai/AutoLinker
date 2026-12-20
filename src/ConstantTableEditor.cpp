#include "ConstantTableEditor.h"

#if defined(_M_IX86)
#include "AIChatToolingInternal.h"
#include "IDEFacade.h"

#include <algorithm>
#include <string_view>
#include <unordered_map>

namespace ConstantTableEditor {
namespace {

constexpr std::string_view longPrefix = "“#e2txt_long_text#";
constexpr std::string_view lengthPrefix = "<文本长度:";

std::string_view TrimLeft(std::string_view text)
{
	const auto start = text.find_first_not_of(" \t");
	return start == text.npos ? std::string_view{} : text.substr(start);
}

std::string_view Trim(std::string_view text)
{
	text = TrimLeft(text);
	return text.substr(0, text.find_last_not_of(" \t") + 1);
}

std::string LengthMarker(const Row& row)
{
	return "<文本长度: " + std::to_string(row.value.size()) + ">";
}

// GBK 双字节字符的尾字节可能恰好是反斜杠。
std::string EscapeText(std::string_view text)
{
	std::string result;
	for (size_t i = 0; i < text.size(); ++i) {
		if (IsDBCSLeadByteEx(CP_ACP, static_cast<BYTE>(text[i])) && i + 1 < text.size()) {
			result.append(text.substr(i, 2));
			++i;
			continue;
		}
		switch (text[i]) {
		case '\\': result += "\\\\"; break;
		case '\r': result += "\\r"; break;
		case '\n': result += "\\n"; break;
		case '\t': result += "\\t"; break;
		case '"': result += "\\x22"; break;
		default: result += text[i]; break;
		}
	}
	return result;
}

bool DecodeText(std::string_view text, std::string& out)
{
	for (size_t i = 0; i < text.size(); ++i) {
		if (IsDBCSLeadByteEx(CP_ACP, static_cast<BYTE>(text[i])) && i + 1 < text.size()) {
			out.append(text.substr(i, 2));
			++i;
			continue;
		}
		if (text[i] != '\\') {
			out += text[i];
			continue;
		}
		if (++i >= text.size()) {
			return false;
		}
		switch (text[i]) {
		case '\\': out += '\\'; break;
		case 'r': out += '\r'; break;
		case 'n': out += '\n'; break;
		case 't': out += '\t'; break;
		case 'x':
			if (text.substr(i, 3) != "x22") {
				return false;
			}
			out += '"';
			i += 2;
			break;
		default: return false;
		}
	}
	return true;
}

bool ParseLine(std::string_view line, Row& row)
{
	constexpr std::string_view directive = ".常量";
	if (!line.starts_with(directive) || line.size() == directive.size() ||
		(line[directive.size()] != ' ' && line[directive.size()] != '\t')) {
		return false;
	}
	line.remove_prefix(directive.size());
	const auto comma = line.find(',');
	if (comma == line.npos) {
		return false;
	}
	row.name = Trim(line.substr(0, comma));
	line = TrimLeft(line.substr(comma + 1));
	if (!line.starts_with('"')) {
		return false;
	}
	line.remove_prefix(1);
	// 普通文本正文也可能包含 ASCII 引号，只有全角右引号后的引号才能结束该字段。
	constexpr std::string_view rightQuote = "”";
	size_t end = line.find('"');
	if (line.starts_with("“")) {
		const auto close = line.find("”\"");
		if (close != line.npos) {
			end = close + rightQuote.size();
		}
	}
	if (end == line.npos) {
		return false;
	}
	row.value = line.substr(0, end);
	row.placeholder = row.value.starts_with(lengthPrefix) && row.value.ends_with('>');
	line = TrimLeft(line.substr(end + 1));
	if (line.empty()) {
		return true;
	}
	if (!line.starts_with(',')) {
		return false;
	}
	line.remove_prefix(1);
	const auto comment = line.find(',');
	const auto visibility = Trim(line.substr(0, comment));
	if (!visibility.empty() && visibility != "公开") {
		return false;
	}
	row.isPublic = !visibility.empty();
	if (comment != line.npos) {
		line.remove_prefix(comment + 1);
		if (line.starts_with(' ')) {
			line.remove_prefix(1);
		}
		row.comment = line;
	}
	return true;
}

bool ParseTable(const std::string& code, Table& rows)
{
	if (code.find('\0') != std::string::npos) {
		return false;
	}
	std::string_view rest(code);
	bool header = false;
	while (!rest.empty()) {
		const auto end = rest.find_first_of("\r\n");
		const auto line = TrimLeft(rest.substr(0, end));
		rest = end == rest.npos ? std::string_view{} : rest.substr(end + 1);
		if (line.empty()) {
			continue;
		}
		if (!header && rows.empty() && Trim(line) == ".版本 2") {
			header = true;
			continue;
		}
		if (!ParseLine(line, rows.emplace_back())) {
			return false;
		}
	}
	return header || !rows.empty();
}

struct SavedView {
	IDEFacade& ide = IDEFacade::Instance();
	int row = -1;
	int column = -1;
	int top = -1;

	SavedView()
	{
		ide.GetCaretPosition(row, column);
		ide.TryGetActiveEditorVerticalScrollPos(top);
	}

	~SavedView()
	{
		if (ide.GetActiveWindowType() == IDEFacade::ActiveWindowType::ConstResource) {
			ide.RunBlkClearAllDef();
			if (row >= 0 && column >= 0) {
				ide.MoveCaret(row, column);
			}
			if (top >= 0) {
				ide.RunScrollSpecVertPos(top);
			}
		}
	}
};

bool SelectCell(int row, int column)
{
	auto& ide = IDEFacade::Instance();
	int actualRow = -1;
	int actualColumn = -1;
	return ide.GetActiveWindowType() == IDEFacade::ActiveWindowType::ConstResource &&
		ide.MoveCaret(row, column) && ide.GetCaretPosition(actualRow, actualColumn) &&
		actualRow == row && actualColumn == column;
}

using RowIndex = std::unordered_map<std::string, size_t>;

bool IndexRows(const Table& rows, RowIndex& index)
{
	for (size_t i = 0; i < rows.size(); ++i) {
		if (!rows[i].name.empty() && !index.emplace(rows[i].name, i).second) {
			return false;
		}
	}
	return true;
}

// 其他 IDE 版本只能取到 SDK 显示值。占位符保留在原行，不把它当作正文写回。
bool ReadVisibleCells(const Table& copied, const RowIndex& index, Table& rows)
{
	SavedView view;
	auto& ide = view.ide;
	for (int number = 1; ; ++number) {
		std::string name;
		if (!ide.TryGetConstResourceName(number, name) &&
			(!ide.RunScrollSpecVertPos(number) || !ide.TryGetConstResourceName(number, name))) {
			break;
		}
		auto& row = rows.emplace_back();
		if (name.empty()) {
			if (!ide.TryGetConstResourceComment(number, row.comment)) {
				return false;
			}
			continue;
		}
		const auto it = index.find(name);
		if (it == index.end()) {
			return false;
		}
		row = copied[it->second];
		std::string value;
		if (!ide.TryGetConstResourceValue(number, value)) {
			return false;
		}
		if (value == "“" + row.value + "”") {
			row.value = value;
		}
	}
	RowIndex actual;
	return IndexRows(rows, actual) && actual.size() == index.size();
}

} // namespace

std::string Source(const Table& rows)
{
	std::string code = ".版本 2\r\n\r\n";
	for (const auto& row : rows) {
		code += ".常量 " + row.name + ", \"";
		if (row.longText) {
			code += longPrefix;
			code += EscapeText(row.value);
			code += "”";
		}
		else {
			code += row.value;
		}
		code += '"';
		if (row.isPublic || !row.comment.empty()) {
			code += row.isPublic ? ", 公开" : ", ";
		}
		if (!row.comment.empty()) {
			code += ", " + row.comment;
		}
		code += "\r\n";
	}
	return code;
}

static bool ReadTable(Table& rows, std::string& trace, std::string& error, bool forMirror)
{
	rows.clear();
	trace.clear();
	error.clear();
	auto& ide = IDEFacade::Instance();
	if (!forMirror && ide.GetActiveWindowType() != IDEFacade::ActiveWindowType::ConstResource) {
		error = "constant table is not active";
		return false;
	}
	std::string code;
	Table copied;
	RowIndex index;
	std::vector<e571::ConstResourceRecord> records;
	const bool native = e571::TryReadConstResourceRecords(records, code, forMirror);
	if (native && records.empty()) {
		trace = "const_empty_table";
		return true;
	}
	if (native && std::all_of(records.begin(), records.end(), [](const auto& row) { return row.name.empty(); })) {
		code = ".版本 2";
	}
	if (!code.empty()) {
		trace = "read_by_direct_formatter";
	}
	else if (forMirror || !TryGetCurrentPageCodeLocalForAI(code, trace, 6, 40)) {
		error = "could not read the constant table";
		return false;
	}
	if (!ParseTable(code, copied) || !IndexRows(copied, index)) {
		error = "could not read unambiguous constant rows";
		return false;
	}
	if (!native) {
		trace += "|const_sdk_rows";
		if (!ReadVisibleCells(copied, index, rows)) {
			error = "constant table SDK rows do not match the copied page";
			return false;
		}
		return true;
	}

	// 整页复制会省略分隔行。用资源记录还原物理顺序、文本和备注，其他值沿用 IDE 格式。
	rows.reserve(records.size());
	size_t restored = 0;
	for (const auto& record : records) {
		auto& row = rows.emplace_back();
		const auto it = index.find(record.name);
		if (it != index.end()) {
			row = copied[it->second];
			index.erase(it);
		}
		else if (!record.name.empty()) {
			error = "constant record missing from copied page";
			return false;
		}
		row.comment = record.comment;
		row.isPublic = record.isPublic;
		if (record.isText) {
			row.placeholder = false;
		}
		if (record.isLongText) {
			row.longText = true;
			row.value = record.text;
		}
		else if (record.isText) {
			row.longText = false;
			if (record.text == row.value && row.value.starts_with("“") && row.value.ends_with("”")) {
				++restored;
			}
			row.value = "“" + record.text + "”";
		}
	}
	if (!index.empty()) {
		error = "constant table changed while reading";
		return false;
	}
	trace += "|const_native_rows=" + std::to_string(rows.size()) + "|const_quotes_restored=" + std::to_string(restored);
	return true;
}

bool Read(Table& rows, std::string& trace, std::string& error)
{
	return ReadTable(rows, trace, error, false);
}

bool TryReadMirrorSource(std::string& code)
{
	if (GetWindowThreadProcessId(IDEFacade::Instance().GetMainWindow(), nullptr) != GetCurrentThreadId()) {
		return false;
	}
	Table rows;
	std::string trace;
	std::string error;
	if (!ReadTable(rows, trace, error, true)) {
		return false;
	}
	code = Source(rows);
	return true;
}

namespace {

bool ResolveValues(Table& rows, const Table& live, const RowIndex& byName, const RowIndex& targetNames)
{
	for (size_t i = 0; i < rows.size(); ++i) {
		auto& row = rows[i];
		const auto it = byName.find(row.name);
		const Row* old = it == byName.end() ? nullptr : &live[it->second];
		if (!old && rows.size() == live.size() && !row.name.empty() &&
			!live[i].name.empty() && !targetNames.contains(live[i].name)) {
			old = &live[i]; // 仅重命名时沿用同一行的存储类型。
		}
		if (row.placeholder) {
			if (old && old->placeholder && row.value == old->value) {
				continue;
			}
			if (!old || !old->longText || row.value != LengthMarker(*old)) {
				return false;
			}
			row.value = old->value;
			row.longText = true;
			row.placeholder = false;
		}
		// 已有普通文本可能恰好以长文本前缀开头。只有新行或原生长文本需要解码。
		else if ((!old || old->longText) && row.value.starts_with(longPrefix)) {
			constexpr std::string_view right = "”";
			const std::string_view value(row.value);
			std::string decoded;
			if (!value.ends_with(right) ||
				!DecodeText(value.substr(longPrefix.size(), value.size() - longPrefix.size() - right.size()), decoded)) {
				return false;
			}
			row.value = std::move(decoded);
			row.longText = true;
		}
		else if (old && old->longText) {
			// 兼容以普通文本表达式替换旧长度标记的写法，保留原来的长文本类型。
			constexpr std::string_view left = "“";
			constexpr std::string_view right = "”";
			if (!row.value.starts_with(left) || !row.value.ends_with(right)) {
				return false;
			}
			row.value = row.value.substr(left.size(), row.value.size() - left.size() - right.size());
			row.longText = true;
		}
	}
	return true;
}

bool RemoveRow(int number)
{
	auto& ide = IDEFacade::Instance();
	ide.RunBlkClearAllDef();
	if (!SelectCell(number, 0) || !ide.RunBlkAddDef(number, number)) {
		return false;
	}
	const bool removed = ide.RunRemove();
	ide.RunBlkClearAllDef();
	return removed;
}

bool InsertRow(int number, int count, bool longText)
{
	auto& ide = IDEFacade::Instance();
	if (longText) {
		// IDE 只支持在光标后方插入长文本，首行插入需要一行临时分隔行。
		if (number == 1 && !InsertRow(1, count, false)) {
			return false;
		}
		const int previous = (std::max)(1, number - 1);
		return SelectCell(previous, 0) && ide.RunInsertNewLongtext() &&
			(number != 1 || RemoveRow(1));
	}
	if (count == 0) {
		return ide.RunInsertNewConstRes();
	}
	if (number > count) {
		return SelectCell(count, 0) && ide.RunInsertNewAtNext();
	}
	return SelectCell(number, 0) && ide.RunInsertNew();
}

bool UpdateRow(int number, const Row* old, const Row& next)
{
	auto& ide = IDEFacade::Instance();
	const auto set = [&](int column, const std::string& value) {
		return SelectCell(number, column) && ide.SetAndCompileCurrentItemText(value, true);
	};
	if ((!old || old->name != next.name) && !set(0, next.name)) {
		return false;
	}
	if (old ? old->value != next.value : !next.value.empty()) {
		if (!set(1, next.longText ? "“" + next.value + "”" : next.value)) {
			return false;
		}
	}
	if ((old && old->isPublic) != next.isPublic &&
		(!SelectCell(number, 2) || !ide.InsertText(" ", true))) {
		return false;
	}
	if (old ? old->comment != next.comment : !next.comment.empty()) {
		return set(3, next.comment);
	}
	return true;
}

struct RowEdit {
	int number;
	const Row* before;
	const Row* after;
};

// 先对齐两张表，确保操作可以完成再通知 IDE。保留具名行的身份和相对次序。
bool PlanEdits(const Table& before, const Table& after, const RowIndex& oldNames,
	const RowIndex& newNames, std::vector<RowEdit>& edits, std::string& error)
{
	size_t i = 0;
	size_t j = 0;
	while (i < before.size() || j < after.size()) {
		const int number = static_cast<int>(j + 1);
		const Row* old = i < before.size() ? &before[i] : nullptr;
		const Row* next = j < after.size() ? &after[j] : nullptr;
		const bool removing = old && !newNames.contains(old->name);
		const bool adding = next && !oldNames.contains(next->name);
		const bool rename = removing && adding && !old->name.empty() && !next->name.empty();
		if (old && next && (old->name == next->name || rename)) {
			if (old->longText != next->longText || old->placeholder != next->placeholder) {
				error = "cannot change the storage type of an existing long-text constant";
				return false;
			}
			if (*old != *next) {
				edits.push_back({ number, old, next });
			}
			++i;
			++j;
		}
		else if (removing && !(old->name.empty() && adding)) {
			if (old->placeholder) {
				error = "cannot delete a long-text constant without its original value";
				return false;
			}
			edits.push_back({ number, old, nullptr });
			++i;
		}
		else if (adding && !next->placeholder) {
			edits.push_back({ number, nullptr, next });
			++j;
		}
		else {
			error = "cannot reorder existing named constants";
			return false;
		}
	}
	return true;
}

bool ApplyEdits(const std::vector<RowEdit>& edits, int count, std::string& trace)
{
	for (const auto& edit : edits) {
		trace = "const_edit_failed|row=" + std::to_string(edit.number);
		if (!edit.after) {
			if (!RemoveRow(edit.number)) {
				return false;
			}
			--count;
			continue;
		}
		if (!edit.before) {
			if (!InsertRow(edit.number, count, edit.after->longText)) {
				return false;
			}
			++count;
		}
		if (!UpdateRow(edit.number, edit.before, *edit.after)) {
			return false;
		}
	}
	return true;
}

} // namespace

bool Write(const Table& live, const std::string& baseCode, const std::string& newCode,
	e571::NativeRealPageAccessResult& result, std::string& error)
{
	result = {};
	error.clear();
	RowIndex oldNames;
	RowIndex newNames;
	Table base;
	Table target;
	if (!IndexRows(live, oldNames) || !ParseTable(baseCode, base) ||
		!ResolveValues(base, live, oldNames, oldNames) || base != live) {
		result.trace = "const_value_live_base_mismatch";
		error = "constant table changed since the edit base was read";
		return false;
	}
	if (!ParseTable(newCode, target) || !IndexRows(target, newNames) ||
		!ResolveValues(target, live, oldNames, newNames)) {
		result.trace = "const_invalid_target";
		error = "invalid constant row, duplicate name or unmatched long-text length marker";
		return false;
	}
	std::vector<RowEdit> edits;
	if (!PlanEdits(live, target, oldNames, newNames, edits, error)) {
		result.trace = "const_unsupported_edit";
		return false;
	}
	if (edits.empty()) {
		result.pageCode = Source(live);
		result.textBytes = result.pageCode.size();
		result.ok = true;
		return true;
	}

	SavedView view;
	e571::ConstResourceBackup backup;
	if (!live.empty() && !backup.Capture(result.trace)) {
		error = "could not back up the constant table";
		return false;
	}

	Table verified;
	std::string verifyTrace;
	std::string verifyError;
	// 原生复制期间 IDE 会处理窗口消息，提交前再次核对当前表。
	if (!live.empty() && (!Read(verified, verifyTrace, verifyError) || verified != live)) {
		result.trace = "const_changed_during_backup";
		error = "constant table changed during backup";
		return false;
	}
	const bool applied = ApplyEdits(edits, static_cast<int>(live.size()), result.trace);
	const bool readBack = Read(verified, verifyTrace, verifyError);
	if (applied && readBack && verified == target) {
		result.pageCode = Source(verified);
		result.trace = "const_value_in_place_ok|row=" + std::to_string(edits.front().number) +
			"|changed_rows=" + std::to_string(edits.size()) + "|" + verifyTrace;
		result.textBytes = result.pageCode.size();
		result.ok = true;
		return true;
	}

	result.trace += "|const_verify_failed";
	error = verifyError.empty() ? "constant table edit did not match the requested rows" : verifyError;
	if (readBack && verified == live) {
		return false;
	}
	result.rollbackAttempted = true;
	std::string rollbackTrace;
	if (live.empty()) {
		if (view.ide.GetActiveWindowType() == IDEFacade::ActiveWindowType::ConstResource &&
			view.ide.RunMoveBlkSelAll()) {
			view.ide.RunRemove();
		}
	}
	else {
		backup.Restore(rollbackTrace);
	}
	result.rollbackSucceeded = Read(verified, verifyTrace, verifyError) && verified == live;
	result.trace += "|const_rollback=" + std::to_string(result.rollbackSucceeded) + "|" + rollbackTrace;
	return false;
}

} // namespace ConstantTableEditor
#endif
