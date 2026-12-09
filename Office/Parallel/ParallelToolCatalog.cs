using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace Office.Parallel
{
    /// <summary>
    /// 池内作业的静态分类规则：
    /// 1) appType 只接受 excel / word / ppt；
    /// 2) 工具名前缀必须与 appType 一致（拒绝把 Word 工具投到 Excel 实例）；
    /// 3) 明确只读的工具以 ReadOnly=true 打开文件，其余按可读写打开。
    ///
    /// 说明：这里只做保守分类。像 excel_evaluate、excel_analyze_data 这类
    /// 带可选 writeTarget 的"读"工具按可读写处理，避免在只读工作簿上执行写入。
    /// </summary>
    public static class ParallelToolCatalog
    {
        public const string Excel = "excel";
        public const string Word = "word";
        public const string Ppt = "ppt";
        public const string SavePolicyNone = "none";
        public const string SavePolicySave = "save";
        public const string OpenModeOpen = "open";
        public const string OpenModeToolManaged = "toolManaged";

        private static readonly HashSet<string> ExcelReadOnlyTools = new HashSet<string>(StringComparer.Ordinal)
        {
            "excel_diff_sheets",
            "excel_error_scan",
            "excel_formula_audit",
            "excel_get_context",
            "excel_get_protection_status",
            "excel_get_selection",
            "excel_hidden_inventory",
            "excel_list_charts",
            "excel_list_merged_cells",
            "excel_list_sheets",
            "excel_macro_list",
            "excel_range_profile",
            "excel_read_range",
            "excel_search_all",
            "excel_function_catalog",
            "excel_profile_files",
            "excel_query_files"
        };

        private static readonly HashSet<string> WordReadOnlyTools = new HashSet<string>(StringComparer.Ordinal)
        {
            "word_comments_read",
            "word_document_stats",
            "word_equations_list",
            "word_extract_images",
            "word_fields_list",
            "word_find_and_select",
            "word_get_context",
            "word_get_paragraph_info",
            "word_goto_page",
            "word_hidden_text_report",
            "word_images_list",
            "word_list_paragraphs",
            "word_md_export",
            "word_page_map",
            "word_read_selection",
            "word_reading_time",
            "word_repeat_check",
            "word_revisions_list",
            "word_style_audit",
            "word_styles_list",
            "word_table_read",
            "word_tables_list"
        };

        private static readonly HashSet<string> PptReadOnlyTools = new HashSet<string>(StringComparer.Ordinal)
        {
            "ppt_get_presentation_info",
            "ppt_get_slide_content",
            "ppt_list_shapes",
            "ppt_export_images",
            "ppt_export_pdf",
            "ppt_get_thumbnail",
            "ppt_list_layouts",
            "ppt_list_themes",
            "ppt_list_animations",
            "ppt_get_transition",
            "ppt_get_table",
            "ppt_validate_layout"
        };

        /// <summary>
        /// OpenMode=toolManaged 的工具：worker 不预打开文档、不代为保存，由工具自行打开/创建/关闭。
        /// 新增工具必须逐项评审，不能默认放行。
        /// </summary>
        public static readonly HashSet<string> ToolManagedTools = new HashSet<string>(StringComparer.Ordinal)
        {
            "excel_create_workbook",
            "word_compare_documents",
            "word_create_document",
            "ppt_create_presentation"
        };

        public static bool IsSupportedApp(string appType)
        {
            string normalized = NormalizeApp(appType);
            return normalized.Length > 0;
        }

        public static string NormalizeApp(string appType)
        {
            if (string.IsNullOrWhiteSpace(appType))
            {
                return string.Empty;
            }

            string normalized = appType.Trim().ToLowerInvariant();
            if (string.Equals(normalized, Excel, StringComparison.Ordinal)
                || string.Equals(normalized, Word, StringComparison.Ordinal)
                || string.Equals(normalized, Ppt, StringComparison.Ordinal))
            {
                return normalized;
            }
            return string.Empty;
        }

        /// <summary>工具名是否属于指定应用（excel_ / word_ 前缀）。</summary>
        public static bool IsToolForApp(string appType, string toolName)
        {
            string app = NormalizeApp(appType);
            if (app.Length == 0 || string.IsNullOrWhiteSpace(toolName))
            {
                return false;
            }

            string tool = toolName.Trim();
            if (string.Equals(app, Excel, StringComparison.Ordinal))
            {
                return tool.StartsWith("excel_", StringComparison.Ordinal) && tool.Length > "excel_".Length;
            }
            if (string.Equals(app, Ppt, StringComparison.Ordinal))
            {
                return tool.StartsWith("ppt_", StringComparison.Ordinal) && tool.Length > "ppt_".Length;
            }
            return tool.StartsWith("word_", StringComparison.Ordinal) && tool.Length > "word_".Length;
        }

        /// <summary>
        /// 按工具名精确判定读写类型。PPT 描述符的 category 是中文，绝不能依赖 category
        /// 文本（如 category != "read"）判断读写，统一以本方法的显式集合为准。
        /// </summary>
        public static bool IsReadOnlyTool(string appType, string toolName)
        {
            string app = NormalizeApp(appType);
            if (app.Length == 0 || string.IsNullOrWhiteSpace(toolName))
            {
                return false;
            }

            string tool = toolName.Trim();
            if (string.Equals(app, Excel, StringComparison.Ordinal))
            {
                return ExcelReadOnlyTools.Contains(tool);
            }
            if (string.Equals(app, Ppt, StringComparison.Ordinal))
            {
                return PptReadOnlyTools.Contains(tool);
            }
            return WordReadOnlyTools.Contains(tool);
        }

        /// <summary>返回 open（默认）或 toolManaged；toolManaged 仅限 ToolManagedTools。</summary>
        public static string ResolveOpenMode(string toolName)
        {
            if (string.IsNullOrWhiteSpace(toolName))
            {
                return OpenModeOpen;
            }
            return ToolManagedTools.Contains(toolName.Trim()) ? OpenModeToolManaged : OpenModeOpen;
        }

        /// <summary>单工具（非 office_batch）显式 position=cursor 的统一拒绝消息。</summary>
        public const string SingleToolCursorMessage =
            "position=cursor 只在 office_batch 同一作业内有效；单工具调用请改用 position=paragraph + paragraphIndex。";

        /// <summary>
        /// 单工具 Word 参数归一化：显式 position=cursor（大小写不敏感）一律拒绝；
        /// 省略/空 position 时按工具注入默认值。仅对 appType=word 生效；
        /// 始终返回 arguments 的深拷贝，不修改调用方对象。
        /// </summary>
        public static bool TryNormalizeSingleToolWordArguments(
            string appType,
            string toolName,
            JObject arguments,
            out JObject normalizedArguments,
            out string error)
        {
            normalizedArguments = arguments == null ? new JObject() : (JObject)arguments.DeepClone();
            error = string.Empty;

            if (!string.Equals(NormalizeApp(appType), Word, StringComparison.Ordinal))
            {
                return true;
            }

            string tool = string.IsNullOrWhiteSpace(toolName) ? string.Empty : toolName.Trim();
            JToken positionToken = normalizedArguments["position"];
            if (positionToken != null && positionToken.Type == JTokenType.String)
            {
                string position = (positionToken.Value<string>() ?? string.Empty).Trim();
                if (string.Equals(position, "cursor", StringComparison.OrdinalIgnoreCase))
                {
                    error = SingleToolCursorMessage;
                    return false;
                }
                if (position.Length > 0)
                {
                    return true;
                }
            }
            else if (positionToken != null && positionToken.Type != JTokenType.Null)
            {
                // 非字符串 position 交给工具自身校验，不用默认值覆盖。
                return true;
            }

            string defaultPosition = ResolveSingleToolDefaultPosition(tool, normalizedArguments);
            if (defaultPosition.Length > 0)
            {
                normalizedArguments["position"] = defaultPosition;
            }
            return true;
        }

        /// <summary>单工具省略 position 时的默认值；不在清单中的工具返回空字符串（保持原行为）。</summary>
        private static string ResolveSingleToolDefaultPosition(string toolName, JObject arguments)
        {
            if (string.Equals(toolName, "word_insert_text", StringComparison.Ordinal)
                || string.Equals(toolName, "word_insert_table", StringComparison.Ordinal)
                || string.Equals(toolName, "word_insert_image", StringComparison.Ordinal)
                || string.Equals(toolName, "word_insert_equation", StringComparison.Ordinal)
                || string.Equals(toolName, "word_md_import", StringComparison.Ordinal)
                || string.Equals(toolName, "word_doc_merge", StringComparison.Ordinal))
            {
                return "end";
            }
            if (string.Equals(toolName, "word_generate_toc", StringComparison.Ordinal))
            {
                return "start";
            }
            if (string.Equals(toolName, "word_section_manage", StringComparison.Ordinal))
            {
                JToken actionToken = arguments == null ? null : arguments["action"];
                string action = actionToken != null && actionToken.Type == JTokenType.String
                    ? (actionToken.Value<string>() ?? string.Empty).Trim()
                    : string.Empty;
                if (string.Equals(action, "insert", StringComparison.OrdinalIgnoreCase))
                {
                    return "end";
                }
            }
            return string.Empty;
        }

        /// <summary>返回 none / save；无法识别时返回 null（调用方按 INVALID_PARAMS 拒绝）。</summary>
        public static string NormalizeSavePolicy(string savePolicy)
        {
            if (string.IsNullOrWhiteSpace(savePolicy))
            {
                return SavePolicyNone;
            }

            string normalized = savePolicy.Trim().ToLowerInvariant();
            if (string.Equals(normalized, SavePolicyNone, StringComparison.Ordinal))
            {
                return SavePolicyNone;
            }
            if (string.Equals(normalized, SavePolicySave, StringComparison.Ordinal))
            {
                return SavePolicySave;
            }
            return null;
        }
    }
}
