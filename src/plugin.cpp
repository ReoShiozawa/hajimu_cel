extern "C" {
#include "hajimu_plugin.h"
}

#include "jp_cel/cel.hpp"

#include <cmath>
#include <string>
#include <vector>

namespace {

using jp_cel::CellValue;

std::string as_string(const Value& value) {
    if (value.type == VALUE_STRING && value.string.data) return value.string.data;
    if (value.type == VALUE_NUMBER) return jp_cel::cell_value_to_string(jp_cel::make_number(value.number));
    if (value.type == VALUE_BOOL) return value.boolean ? "真" : "偽";
    return "";
}

int as_int(const Value& value) {
    return value.type == VALUE_NUMBER ? static_cast<int>(std::llround(value.number)) : 0;
}

double as_number(const Value& value) {
    if (value.type == VALUE_NUMBER) return value.number;
    if (value.type == VALUE_BOOL) return value.boolean ? 1.0 : 0.0;
    if (value.type == VALUE_STRING && value.string.data) return std::strtod(value.string.data, nullptr);
    return 0.0;
}

bool as_bool(const Value& value) {
    if (value.type == VALUE_BOOL) return value.boolean;
    if (value.type == VALUE_NUMBER) return value.number != 0.0;
    if (value.type == VALUE_STRING && value.string.data) {
        std::string text = value.string.data;
        return text == "真" || text == "true" || text == "TRUE" || text == "1";
    }
    return false;
}

CellValue to_cell_value(const Value& value) {
    if (value.type == VALUE_NUMBER) return jp_cel::make_number(value.number);
    if (value.type == VALUE_BOOL) return jp_cel::make_bool(value.boolean);
    if (value.type == VALUE_STRING && value.string.data) return jp_cel::make_text(value.string.data);
    return jp_cel::make_blank();
}

Value from_cell_value(const CellValue& value) {
    switch (value.kind) {
        case jp_cel::CellKind::Number:
            return hajimu_number(value.number);
        case jp_cel::CellKind::Boolean:
            return hajimu_bool(value.boolean);
        case jp_cel::CellKind::Text:
        case jp_cel::CellKind::Formula:
            return hajimu_string(value.text.c_str());
        default:
            return hajimu_null();
    }
}

std::vector<std::vector<CellValue>> to_table(const Value& value) {
    std::vector<std::vector<CellValue>> rows;
    if (value.type == VALUE_MATRIX) {
        double* data = hajimu_matrix_f64_data(const_cast<Value*>(&value));
        int row_count = hajimu_matrix_rows(const_cast<Value*>(&value));
        int col_count = hajimu_matrix_cols(const_cast<Value*>(&value));
        int row_stride = hajimu_matrix_row_stride(const_cast<Value*>(&value));
        int col_stride = hajimu_matrix_col_stride(const_cast<Value*>(&value));
        int offset = hajimu_matrix_offset(const_cast<Value*>(&value));
        for (int r = 0; data && r < row_count; r++) {
            std::vector<CellValue> row;
            for (int c = 0; c < col_count; c++) row.push_back(jp_cel::make_number(data[offset + r * row_stride + c * col_stride]));
            rows.push_back(std::move(row));
        }
        return rows;
    }
    if (value.type != VALUE_ARRAY) return rows;
    for (int r = 0; r < value.array.length; r++) {
        const Value& item = value.array.elements[r];
        std::vector<CellValue> row;
        if (item.type == VALUE_ARRAY) {
            for (int c = 0; c < item.array.length; c++) row.push_back(to_cell_value(item.array.elements[c]));
        } else {
            row.push_back(to_cell_value(item));
        }
        rows.push_back(std::move(row));
    }
    return rows;
}

std::vector<int> to_int_list(const Value& value) {
    std::vector<int> items;
    if (value.type == VALUE_ARRAY) {
        for (int i = 0; i < value.array.length; i++) items.push_back(as_int(value.array.elements[i]));
    } else if (value.type == VALUE_NUMBER) {
        items.push_back(as_int(value));
    }
    return items;
}

Value from_table(const std::vector<std::vector<CellValue>>& rows) {
    Value outer = hajimu_array();
    for (const auto& row : rows) {
        Value inner = hajimu_array();
        for (const auto& cell : row) hajimu_array_push(&inner, from_cell_value(cell));
        hajimu_array_push(&outer, inner);
    }
    return outer;
}

Value from_strings(const std::vector<std::string>& items) {
    Value arr = hajimu_array();
    for (const auto& item : items) hajimu_array_push(&arr, hajimu_string(item.c_str()));
    return arr;
}

Value fn_new_workbook(int, Value*) {
    return hajimu_number(jp_cel::new_workbook());
}

Value fn_open_workbook(int argc, Value* argv) {
    if (argc < 1 || argv[0].type != VALUE_STRING) return hajimu_number(0);
    return hajimu_number(jp_cel::open_workbook(as_string(argv[0])));
}

Value fn_save_workbook(int argc, Value* argv) {
    if (argc < 1) return hajimu_bool(false);
    return hajimu_bool(jp_cel::save_workbook(as_int(argv[0])));
}

Value fn_save_workbook_as(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::save_workbook_as(as_int(argv[0]), as_string(argv[1])));
}

// The checked entry points do not coerce strings into IDs, formulas or numbers.
bool bounded_id(const Value& v,int lo,int hi){
    return v.type==VALUE_NUMBER && std::isfinite(v.number) && v.number>=lo && v.number<=hi && std::trunc(v.number)==v.number;
}
bool valid_filename(const Value& v){
    return v.type==VALUE_STRING && v.string.data && v.string.byte_length>0 &&
           std::string(v.string.data,size_t(v.string.byte_length)).find('\0')==std::string::npos;
}
Value fn_save_new(int n,Value* v){
    return hajimu_bool(n==2 && bounded_id(v[0],1,INT32_MAX) && valid_filename(v[1]) &&
                       jp_cel::save_workbook_new(as_int(v[0]),as_string(v[1])));
}
Value fn_edit_begin(int n,Value* v){
    return hajimu_number(n==1 && valid_filename(v[0])?jp_cel::open_workbook_locked(as_string(v[0])):0);
}
Value fn_edit_commit(int n,Value* v){
    return hajimu_bool(n==1 && bounded_id(v[0],1,INT32_MAX) && jp_cel::commit_workbook_locked(as_int(v[0])));
}
Value fn_append_rows(int n,Value* v){
    if(n!=3 || !bounded_id(v[0],1,INT32_MAX) || !bounded_id(v[1],0,1048576) || v[2].type!=VALUE_ARRAY)
        return hajimu_bool(false);
    auto& data=v[2].array;size_t cells=0,bytes=0;
    if(data.length<1 || data.length>4096)return hajimu_bool(false);
    for(int i=0;i<data.length;++i){
        auto& row=data.elements[i];
        if(row.type!=VALUE_ARRAY || row.array.length<1 || row.array.length>256)return hajimu_bool(false);
        cells+=size_t(row.array.length);if(cells>65536)return hajimu_bool(false);
        for(int j=0;j<row.array.length;++j){
            auto& a=row.array.elements[j];
            if(a.type==VALUE_STRING){
                if(!a.string.data || a.string.byte_length<0 || a.string.byte_length>32767)return hajimu_bool(false);
                bytes+=size_t(a.string.byte_length);
                // XML 1.0 does not allow controls other than tab, LF, CR.
                for(int k=0;k<a.string.byte_length;++k){
                    auto ch=static_cast<unsigned char>(a.string.data[k]);
                    if(ch<32 && ch!=9 && ch!=10 && ch!=13)return hajimu_bool(false);
                }
            }else if(a.type==VALUE_NUMBER){if(!std::isfinite(a.number))return hajimu_bool(false);}
            else if(a.type!=VALUE_NULL && a.type!=VALUE_BOOL)return hajimu_bool(false);
        }
        if(bytes>(8u<<20))return hajimu_bool(false);
    }
    return hajimu_bool(jp_cel::append_rows(as_int(v[0]),as_int(v[1]),to_table(v[2])));
}
Value fn_close_workbook(int argc, Value* argv) {
    if (argc < 1) return hajimu_bool(false);
    return hajimu_bool(jp_cel::close_workbook(as_int(argv[0])));
}

Value fn_dirty(int argc, Value* argv) {
    if (argc < 1) return hajimu_bool(false);
    return hajimu_bool(jp_cel::workbook_dirty(as_int(argv[0])));
}

Value fn_sheet_add(int argc, Value* argv) {
    if (argc < 2) return hajimu_number(0);
    return hajimu_number(jp_cel::add_sheet(as_int(argv[0]), as_string(argv[1])));
}

Value fn_sheet_get(int argc, Value* argv) {
    if (argc < 2) return hajimu_number(0);
    return hajimu_number(jp_cel::get_sheet(as_int(argv[0]), as_string(argv[1])));
}

Value fn_sheet_by_index(int argc, Value* argv) {
    if (argc < 2) return hajimu_number(0);
    return hajimu_number(jp_cel::get_sheet_by_index(as_int(argv[0]), as_int(argv[1])));
}

Value fn_sheet_delete(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::delete_sheet(as_int(argv[0]), as_string(argv[1])));
}

Value fn_sheet_rename(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::rename_sheet(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_sheet_duplicate(int argc, Value* argv) {
    if (argc < 3) return hajimu_number(0);
    return hajimu_number(jp_cel::duplicate_sheet(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_sheet_names(int argc, Value* argv) {
    if (argc < 1) return hajimu_array();
    return from_strings(jp_cel::sheet_names(as_int(argv[0])));
}

Value fn_used_range(int argc, Value* argv) {
    if (argc < 1) return hajimu_string("A1:A1");
    return hajimu_string(jp_cel::used_range(as_int(argv[0])).c_str());
}

Value fn_set_cell(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_cell(as_int(argv[0]), as_string(argv[1]), to_cell_value(argv[2])));
}

Value fn_get_cell(int argc, Value* argv) {
    if (argc < 2) return hajimu_null();
    auto value = jp_cel::get_cell(as_int(argv[0]), as_string(argv[1]));
    return value ? from_cell_value(*value) : hajimu_null();
}

Value fn_formula(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_formula(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_clear_cell(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::clear_cell(as_int(argv[0]), as_string(argv[1])));
}

Value fn_cell_type(int argc, Value* argv) {
    if (argc < 2) return hajimu_string("");
    return hajimu_string(jp_cel::cell_type(as_int(argv[0]), as_string(argv[1])).c_str());
}

Value fn_set_range(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range(as_int(argv[0]), as_string(argv[1]), to_table(argv[2])));
}

Value fn_get_range(int argc, Value* argv) {
    if (argc < 2) return hajimu_array();
    return from_table(jp_cel::get_range(as_int(argv[0]), as_string(argv[1])));
}

Value fn_copy_range(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::copy_range(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_clear_range(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::clear_range(as_int(argv[0]), as_string(argv[1])));
}

Value fn_range_rows(int argc, Value* argv) {
    if (argc < 1) return hajimu_number(0);
    return hajimu_number(jp_cel::range_row_count(as_string(argv[0])));
}

Value fn_range_columns(int argc, Value* argv) {
    if (argc < 1) return hajimu_number(0);
    return hajimu_number(jp_cel::range_column_count(as_string(argv[0])));
}

Value fn_insert_row(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::insert_row(as_int(argv[0]), as_int(argv[1])));
}

Value fn_delete_row(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::delete_row(as_int(argv[0]), as_int(argv[1])));
}

Value fn_insert_column(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::insert_column(as_int(argv[0]), as_string(argv[1])));
}

Value fn_delete_column(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::delete_column(as_int(argv[0]), as_string(argv[1])));
}

Value fn_range_bold(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_bold(as_int(argv[0]), as_string(argv[1]), as_bool(argv[2])));
}

Value fn_range_font_color(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_font_color(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_range_bg(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_background(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_range_format(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_number_format(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_col_width(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_column_width(as_int(argv[0]), as_string(argv[1]), as_number(argv[2])));
}

Value fn_auto_width(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::auto_width(as_int(argv[0]), as_string(argv[1])));
}

Value fn_range_border(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_border(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_range_centered(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_centered(as_int(argv[0]), as_string(argv[1])));
}

Value fn_range_wrap(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_range_wrap(as_int(argv[0]), as_string(argv[1]), as_bool(argv[2])));
}

Value fn_row_height(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_row_height(as_int(argv[0]), as_int(argv[1]), as_number(argv[2])));
}

Value fn_merge_range(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::merge_range(as_int(argv[0]), as_string(argv[1])));
}

Value fn_unmerge_range(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::unmerge_range(as_int(argv[0]), as_string(argv[1])));
}

Value fn_set_filter(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::set_filter(as_int(argv[0]), as_string(argv[1])));
}

Value fn_clear_filter(int argc, Value* argv) {
    if (argc < 1) return hajimu_bool(false);
    return hajimu_bool(jp_cel::clear_filter(as_int(argv[0])));
}

Value fn_sort_range(int argc, Value* argv) {
    if (argc < 4) return hajimu_bool(false);
    return hajimu_bool(jp_cel::sort_range(as_int(argv[0]), as_string(argv[1]), as_string(argv[2]), as_bool(argv[3])));
}

Value fn_remove_duplicates(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::remove_duplicates(as_int(argv[0]), as_string(argv[1]), to_int_list(argv[2])));
}

Value fn_make_table(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::make_table(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_recalculate(int argc, Value* argv) {
    if (argc < 1) return hajimu_bool(false);
    return hajimu_bool(jp_cel::request_recalculation(as_int(argv[0])));
}

Value fn_csv_read(int argc, Value* argv) {
    if (argc < 1) return hajimu_array();
    return from_table(jp_cel::read_csv(as_string(argv[0])));
}

Value fn_csv_write(int argc, Value* argv) {
    if (argc < 2) return hajimu_bool(false);
    return hajimu_bool(jp_cel::write_csv(as_string(argv[0]), to_table(argv[1])));
}

Value fn_csv_spreadsheet(int argc,Value* argv){
    if(argc<2)return hajimu_bool(false);return hajimu_bool(jp_cel::write_csv_spreadsheet(as_string(argv[0]),to_table(argv[1])));
}
Value fn_range_csv_spreadsheet(int argc,Value* argv){
    if(argc<3)return hajimu_bool(false);return hajimu_bool(jp_cel::range_to_csv_spreadsheet(as_int(argv[0]),as_string(argv[1]),as_string(argv[2])));
}
Value fn_csv_to_sheet(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::csv_to_sheet(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_range_to_csv(int argc, Value* argv) {
    if (argc < 3) return hajimu_bool(false);
    return hajimu_bool(jp_cel::range_to_csv(as_int(argv[0]), as_string(argv[1]), as_string(argv[2])));
}

Value fn_sum_formula(int argc, Value* argv) {
    if (argc < 1) return hajimu_string("");
    return hajimu_string(jp_cel::sum_formula(as_string(argv[0])).c_str());
}

Value fn_avg_formula(int argc, Value* argv) {
    if (argc < 1) return hajimu_string("");
    return hajimu_string(jp_cel::average_formula(as_string(argv[0])).c_str());
}

Value fn_count_formula(int argc, Value* argv) {
    if (argc < 1) return hajimu_string("");
    return hajimu_string(jp_cel::count_formula(as_string(argv[0])).c_str());
}

Value fn_conditional_sum_formula(int argc, Value* argv) {
    if (argc < 3) return hajimu_string("");
    return hajimu_string(jp_cel::conditional_sum_formula(as_string(argv[0]), as_string(argv[1]), as_string(argv[2])).c_str());
}

Value fn_date_serial(int argc, Value* argv) {
    if (argc < 1) return hajimu_number(0);
    return hajimu_number(jp_cel::date_serial(as_string(argv[0])));
}

Value fn_date_from_serial(int argc, Value* argv) {
    if (argc < 1) return hajimu_string("");
    return hajimu_string(jp_cel::date_from_serial(as_number(argv[0])).c_str());
}

Value fn_last_error(int, Value*) {
    return hajimu_string(jp_cel::last_error().c_str());
}

Value fn_has_error(int, Value*) {
    return hajimu_bool(jp_cel::has_error());
}

Value fn_clear_error(int, Value*) {
    jp_cel::clear_error();
    return hajimu_null();
}

HajimuPluginFunc functions[] = {
    {"新規作成", fn_new_workbook, 0, 0},
    {"開く", fn_open_workbook, 1, 1},
    {"新規ファイル保存",fn_save_new,2,2},{"save_new",fn_save_new,2,2},
    {"排他編集",fn_edit_begin,1,1},{"edit_open",fn_edit_begin,1,1},
    {"排他確定",fn_edit_commit,1,1},{"edit_commit",fn_edit_commit,1,1},
    {"行末追加",fn_append_rows,3,3},{"append_rows",fn_append_rows,3,3},
    {"保存", fn_save_workbook, 1, 1},
    {"別名保存", fn_save_workbook_as, 2, 2},
    {"閉じる", fn_close_workbook, 1, 1},
    {"変更あり", fn_dirty, 1, 1},
    {"シート追加", fn_sheet_add, 2, 2},
    {"シート", fn_sheet_get, 2, 2},
    {"シート番号", fn_sheet_by_index, 2, 2},
    {"シート削除", fn_sheet_delete, 2, 2},
    {"シート名変更", fn_sheet_rename, 3, 3},
    {"シート複製", fn_sheet_duplicate, 3, 3},
    {"シート一覧", fn_sheet_names, 1, 1},
    {"使用範囲", fn_used_range, 1, 1},
    {"セル設定", fn_set_cell, 3, 3},
    {"セル取得", fn_get_cell, 2, 2},
    {"セル数式", fn_formula, 3, 3},
    {"セル空にする", fn_clear_cell, 2, 2},
    {"セル型", fn_cell_type, 2, 2},
    {"範囲設定", fn_set_range, 3, 3},
    {"範囲取得", fn_get_range, 2, 2},
    {"範囲コピー", fn_copy_range, 3, 3},
    {"範囲クリア", fn_clear_range, 2, 2},
    {"範囲行数", fn_range_rows, 1, 1},
    {"範囲列数", fn_range_columns, 1, 1},
    {"行追加", fn_insert_row, 2, 2},
    {"行削除", fn_delete_row, 2, 2},
    {"列追加", fn_insert_column, 2, 2},
    {"列削除", fn_delete_column, 2, 2},
    {"範囲太字", fn_range_bold, 3, 3},
    {"範囲文字色", fn_range_font_color, 3, 3},
    {"範囲背景色", fn_range_bg, 3, 3},
    {"範囲表示形式", fn_range_format, 3, 3},
    {"列幅設定", fn_col_width, 3, 3},
    {"自動幅", fn_auto_width, 2, 2},
    {"範囲罫線", fn_range_border, 3, 3},
    {"範囲中央揃え", fn_range_centered, 2, 2},
    {"範囲折返し", fn_range_wrap, 3, 3},
    {"行高さ設定", fn_row_height, 3, 3},
    {"セル結合", fn_merge_range, 2, 2},
    {"セル結合解除", fn_unmerge_range, 2, 2},
    {"フィルタ設定", fn_set_filter, 2, 2},
    {"フィルタ解除", fn_clear_filter, 1, 1},
    {"並べ替え", fn_sort_range, 4, 4},
    {"重複削除", fn_remove_duplicates, 3, 3},
    {"表にする", fn_make_table, 3, 3},
    {"再計算", fn_recalculate, 1, 1},
    {"CSV読込", fn_csv_read, 1, 1},
    {"CSV書出", fn_csv_write, 2, 2},
    {"表計算用CSV",fn_csv_spreadsheet,2,2},
    {"範囲を表計算CSVへ",fn_range_csv_spreadsheet,3,3},
    {"write_csv_spreadsheet",fn_csv_spreadsheet,2,2},
    {"range_to_csv_spreadsheet",fn_range_csv_spreadsheet,3,3},
    {"CSVをシートへ", fn_csv_to_sheet, 3, 3},
    {"範囲をCSVへ", fn_range_to_csv, 3, 3},
    {"合計式", fn_sum_formula, 1, 1},
    {"平均式", fn_avg_formula, 1, 1},
    {"個数式", fn_count_formula, 1, 1},
    {"条件合計式", fn_conditional_sum_formula, 3, 3},
    {"日付シリアル", fn_date_serial, 1, 1},
    {"シリアル日付", fn_date_from_serial, 1, 1},
    {"最後のエラー", fn_last_error, 0, 0},
    {"エラーあり", fn_has_error, 0, 0},
    {"エラー消去", fn_clear_error, 0, 0},
};

} // namespace

extern "C" {

HAJIMU_PLUGIN_ABI_EXPORT()

HAJIMU_PLUGIN_EXPORT HajimuPluginInfo* hajimu_plugin_init(void) {
    static HajimuPluginInfo info = {
        .name = "jp_cel",
        .version = "0.3.0",
        .author = "HajimuProject開発チーム",
        .description = "はじむからExcel風にxlsx、シート、セル、範囲、CSVを扱う表計算パッケージ",
        .functions = functions,
        .function_count = static_cast<int>(sizeof(functions) / sizeof(functions[0])),
    };
    return &info;
}

HAJIMU_PLUGIN_EXPORT void hajimu_plugin_set_runtime(HajimuRuntime* rt) {
    __hajimu_runtime = rt;
}

} // extern "C"
