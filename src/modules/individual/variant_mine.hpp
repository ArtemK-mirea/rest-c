#pragma once
// ============================================================================
// ВАРИАНТ: анализ структуры затрат предприятия.
//
// Модуль принимает JSON с двумя периодами и массивом статей затрат,
// проверяет данные, считает структуру, динамику, ABC и факторные влияния.
// ============================================================================

#include <algorithm>
#include <cmath>
#include <cstdlib>
#include <set>
#include <sstream>
#include <string>
#include <vector>

#include "../../json.hpp"

namespace TaskVariant {

    struct Item {
        std::string code;
        std::string name;
        std::string group;
        double base = 0.0;
        double current = 0.0;
    };

    struct Input {
        std::string enterprise;
        int base_year = 0;
        int current_year = 0;
        double base_revenue = 0.0;
        double current_revenue = 0.0;
        double base_output = 0.0;
        double current_output = 0.0;
        std::vector<Item> items;
    };

    struct ItemResult {
        std::string code;
        std::string name;
        std::string group;
        double base = 0.0;
        double current = 0.0;
        double share_base = 0.0;
        double share_current = 0.0;
        double delta = 0.0;
        double growth_percent = 0.0;
        bool growth_defined = false;
        double delta_share = 0.0;
    };

    struct GroupResult {
        std::string group;
        std::string name;
        double base = 0.0;
        double current = 0.0;
        double delta = 0.0;
        double share_base = 0.0;
        double share_current = 0.0;
    };

    struct AbcResult {
        int position = 0;
        std::string code;
        std::string name;
        double current = 0.0;
        double share = 0.0;
        double cumulative = 0.0;
        std::string abc_class;
    };

    struct Output {
        std::string enterprise;
        int base_year = 0;
        int current_year = 0;
        double base_total = 0.0;
        double current_total = 0.0;
        double delta_total = 0.0;
        double growth_total_percent = 0.0;
        std::vector<ItemResult> items;
        std::vector<GroupResult> groups;
        std::vector<AbcResult> abc;
        double cost_base = 0.0;
        double cost_current = 0.0;
        double cost_delta = 0.0;
        double cost_impact = 0.0;
        double revenue_impact = 0.0;
        double unit_base = 0.0;
        double unit_current = 0.0;
        double unit_delta = 0.0;
        double output_impact = 0.0;
        double unit_impact = 0.0;
    };

    inline std::string groupName(const std::string& group) {
        if (group == "material") return "Материальные затраты";
        if (group == "labor") return "Оплата труда";
        if (group == "social") return "Страховые взносы";
        if (group == "depreciation") return "Амортизация";
        if (group == "other") return "Прочие затраты";
        return "Неизвестная группа";
    }

    inline bool isGroup(const std::string& group) {
        return group == "material" || group == "labor" || group == "social" ||
               group == "depreciation" || group == "other";
    }

    inline std::string jsonString(const std::string& body, const std::string& key) {
        std::string needle = "\"" + key + "\"";
        size_t pos = body.find(needle);
        if (pos == std::string::npos) return "";
        pos = body.find(':', pos + needle.size());
        if (pos == std::string::npos) return "";
        pos = body.find('"', pos + 1);
        if (pos == std::string::npos) return "";
        std::string result;
        bool escape = false;
        for (size_t i = pos + 1; i < body.size(); ++i) {
            char c = body[i];
            if (escape) {
                if (c == 'n') result += '\n';
                else if (c == 'r') result += '\r';
                else if (c == 't') result += '\t';
                else result += c;
                escape = false;
            } else if (c == '\\') {
                escape = true;
            } else if (c == '"') {
                break;
            } else {
                result += c;
            }
        }
        return result;
    }

    inline double jsonNumber(const std::string& body, const std::string& key) {
        std::string needle = "\"" + key + "\"";
        size_t pos = body.find(needle);
        if (pos == std::string::npos) return 0.0;
        pos = body.find(':', pos + needle.size());
        if (pos == std::string::npos) return 0.0;
        const char* begin = body.c_str() + pos + 1;
        char* end = nullptr;
        double value = std::strtod(begin, &end);
        if (end == begin || !std::isfinite(value)) return 0.0;
        return value;
    }

    inline std::vector<std::string> jsonObjects(const std::string& body, const std::string& key) {
        std::vector<std::string> result;
        std::string needle = "\"" + key + "\"";
        size_t pos = body.find(needle);
        if (pos == std::string::npos) return result;
        size_t array_pos = body.find('[', pos + needle.size());
        if (array_pos == std::string::npos) return result;

        bool in_string = false;
        bool escape = false;
        int depth = 0;
        size_t start = std::string::npos;
        for (size_t i = array_pos + 1; i < body.size(); ++i) {
            char c = body[i];
            if (in_string) {
                if (escape) escape = false;
                else if (c == '\\') escape = true;
                else if (c == '"') in_string = false;
                continue;
            }
            if (c == '"') {
                in_string = true;
            } else if (c == '{') {
                if (depth == 0) start = i;
                ++depth;
            } else if (c == '}') {
                if (depth > 0) {
                    --depth;
                    if (depth == 0 && start != std::string::npos) {
                        result.push_back(body.substr(start, i - start + 1));
                        start = std::string::npos;
                    }
                }
            } else if (c == ']' && depth == 0) {
                break;
            }
        }
        return result;
    }

    inline Input parse(const std::string& body) {
        Input in;
        in.enterprise = jsonString(body, "enterprise");
        in.base_year = static_cast<int>(jsonNumber(body, "base_year"));
        in.current_year = static_cast<int>(jsonNumber(body, "current_year"));
        in.base_revenue = jsonNumber(body, "base_revenue");
        in.current_revenue = jsonNumber(body, "current_revenue");
        in.base_output = jsonNumber(body, "base_output");
        in.current_output = jsonNumber(body, "current_output");

        for (const std::string& object : jsonObjects(body, "items")) {
            Item item;
            item.code = jsonString(object, "code");
            item.name = jsonString(object, "name");
            item.group = jsonString(object, "group");
            item.base = jsonNumber(object, "base");
            item.current = jsonNumber(object, "current");
            in.items.push_back(item);
        }
        return in;
    }

    inline std::string validate(const Input& in) {
        if (in.enterprise.empty()) return "enterprise must not be empty";
        if (in.base_year < 1900 || in.base_year > 2100 ||
            in.current_year < 1900 || in.current_year > 2100 ||
            in.current_year <= in.base_year)
            return "years must be in [1900, 2100] and current_year > base_year";
        if (in.base_revenue <= 0.0 || in.current_revenue <= 0.0)
            return "base_revenue and current_revenue must be > 0";
        if (in.base_output <= 0.0 || in.current_output <= 0.0)
            return "base_output and current_output must be > 0";
        if (in.items.empty()) return "items must not be empty";
        if (in.items.size() > 500) return "items must contain at most 500 rows";

        std::set<std::string> codes;
        double base_total = 0.0, current_total = 0.0;
        for (const Item& item : in.items) {
            if (item.code.empty() || item.name.empty())
                return "item code and name must not be empty";
            if (!codes.insert(item.code).second)
                return "duplicate item code: " + item.code;
            if (!isGroup(item.group))
                return "unknown group: " + item.group;
            if (item.base < 0.0 || item.current < 0.0)
                return "item costs must be >= 0";
            base_total += item.base;
            current_total += item.current;
        }
        if (base_total <= 0.0 || current_total <= 0.0)
            return "total costs must be > 0";
        return "";
    }

    inline double share(double part, double whole) {
        return whole > 0.0 ? part / whole * 100.0 : 0.0;
    }

    inline double round4(double value) {
        return std::round(value * 10000.0) / 10000.0;
    }

    inline Output calculate(const Input& in) {
        Output out;
        out.enterprise = in.enterprise;
        out.base_year = in.base_year;
        out.current_year = in.current_year;
        out.base_total = 0.0;
        out.current_total = 0.0;
        for (const Item& item : in.items) {
            out.base_total += item.base;
            out.current_total += item.current;
        }
        out.delta_total = out.current_total - out.base_total;
        out.growth_total_percent = out.base_total > 0.0
            ? out.delta_total / out.base_total * 100.0 : 0.0;

        out.items.reserve(in.items.size());
        for (const Item& item : in.items) {
            ItemResult r;
            r.code = item.code;
            r.name = item.name;
            r.group = item.group;
            r.base = item.base;
            r.current = item.current;
            r.share_base = share(item.base, out.base_total);
            r.share_current = share(item.current, out.current_total);
            r.delta = item.current - item.base;
            r.growth_defined = item.base > 0.0;
            r.growth_percent = r.growth_defined ? r.delta / item.base * 100.0 : 0.0;
            r.delta_share = r.share_current - r.share_base;
            out.items.push_back(r);
        }

        const std::string groups[5] = { "material", "labor", "social", "depreciation", "other" };
        for (const std::string& group : groups) {
            GroupResult g;
            g.group = group;
            g.name = groupName(group);
            for (const Item& item : in.items) {
                if (item.group == group) {
                    g.base += item.base;
                    g.current += item.current;
                }
            }
            g.delta = g.current - g.base;
            g.share_base = share(g.base, out.base_total);
            g.share_current = share(g.current, out.current_total);
            out.groups.push_back(g);
        }

        std::vector<int> order(in.items.size());
        for (size_t i = 0; i < order.size(); ++i) order[i] = static_cast<int>(i);
        std::sort(order.begin(), order.end(), [&in](int left, int right) {
            if (in.items[left].current != in.items[right].current)
                return in.items[left].current > in.items[right].current;
            return in.items[left].code < in.items[right].code;
        });

        double cumulative = 0.0;
        int position = 1;
        for (int index : order) {
            const Item& item = in.items[index];
            AbcResult a;
            a.position = position++;
            a.code = item.code;
            a.name = item.name;
            a.current = item.current;
            a.share = share(item.current, out.current_total);
            cumulative += a.share;
            if (cumulative > 100.0) cumulative = 100.0;
            a.cumulative = cumulative;
            a.abc_class = cumulative <= 80.0 ? "A" : (cumulative <= 95.0 ? "B" : "C");
            out.abc.push_back(a);
        }

        out.cost_base = out.base_total / in.base_revenue;
        out.cost_current = out.current_total / in.current_revenue;
        out.cost_delta = out.cost_current - out.cost_base;
        out.cost_impact = (out.current_total - out.base_total) / in.base_revenue;
        out.revenue_impact = out.current_total / in.current_revenue
                           - out.current_total / in.base_revenue;

        out.unit_base = out.base_total / in.base_output;
        out.unit_current = out.current_total / in.current_output;
        out.unit_delta = out.unit_current - out.unit_base;
        out.output_impact = (in.current_output - in.base_output) * out.unit_base;
        out.unit_impact = in.current_output * (out.unit_current - out.unit_base);
        return out;
    }

    inline std::string to_json(const Output& out) {
        JObj root;
        root.str("enterprise", out.enterprise);
        root.int_("base_year", out.base_year);
        root.int_("current_year", out.current_year);
        root.num("base_total", round4(out.base_total));
        root.num("current_total", round4(out.current_total));
        root.num("delta_total", round4(out.delta_total));
        root.num("growth_total_percent", round4(out.growth_total_percent));

        JArr items;
        for (const ItemResult& item : out.items) {
            JObj o;
            o.str("code", item.code);
            o.str("name", item.name);
            o.str("group", item.group);
            o.num("base", round4(item.base));
            o.num("current", round4(item.current));
            o.num("share_base", round4(item.share_base));
            o.num("share_current", round4(item.share_current));
            o.num("delta", round4(item.delta));
            if (item.growth_defined) o.num("growth_percent", round4(item.growth_percent));
            else o.null_("growth_percent");
            o.num("delta_share", round4(item.delta_share));
            items.add(o.str());
        }
        root.raw("items", items.str());

        JArr groups;
        for (const GroupResult& group : out.groups) {
            JObj o;
            o.str("group", group.group);
            o.str("name", group.name);
            o.num("base", round4(group.base));
            o.num("current", round4(group.current));
            o.num("delta", round4(group.delta));
            o.num("share_base", round4(group.share_base));
            o.num("share_current", round4(group.share_current));
            groups.add(o.str());
        }
        root.raw("groups", groups.str());

        JArr abc;
        for (const AbcResult& item : out.abc) {
            JObj o;
            o.int_("position", item.position);
            o.str("code", item.code);
            o.str("name", item.name);
            o.num("current", round4(item.current));
            o.num("share", round4(item.share));
            o.num("cumulative", round4(item.cumulative));
            o.str("class", item.abc_class);
            abc.add(o.str());
        }
        root.raw("abc", abc.str());

        JObj cost;
        cost.num("base", round4(out.cost_base));
        cost.num("current", round4(out.cost_current));
        cost.num("delta", round4(out.cost_delta));
        cost.num("cost_impact", round4(out.cost_impact));
        cost.num("revenue_impact", round4(out.revenue_impact));
        root.raw("cost_per_revenue", cost.str());

        JObj unit;
        unit.num("base", round4(out.unit_base));
        unit.num("current", round4(out.unit_current));
        unit.num("delta", round4(out.unit_delta));
        unit.num("output_impact", round4(out.output_impact));
        unit.num("unit_impact", round4(out.unit_impact));
        root.raw("unit_cost", unit.str());
        return root.str();
    }

} // namespace TaskVariant
