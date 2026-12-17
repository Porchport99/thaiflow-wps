/* ThaiFlow: WPS loads these callbacks in a classic script. */
function OnAddinLoad() { return true; }

function scan(paragraphs, whole, target) {
  var plan = {items: [], skipped: 0, ready: 0, spaces: 0, errors: 0};
  var count = paragraphs.Count;
  for (var i = 1; i <= count; i++) {
    try {
      var p = paragraphs.Item(i);
      var range = p.Range;
      var text = range.Text || "";
      var format = p.Format || range.ParagraphFormat;
      var old = Number(format.Alignment);
      if (!/[ก-ฮ]/.test(text) || (whole &&
          (Number(p.OutlineLevel) !== 10 || (old !== 0 && old !== 3 && old !== 9) ||
           range.Tables.Count !== 0 || range.ListFormat.ListType !== 0))) {
        plan.skipped++;
        continue;
      }
      if (/ {2,}/.test(text)) plan.spaces++;
      if (old === target) plan.ready++;
      else plan.items.push({format: format, old: old});
    } catch (e) { plan.errors++; }
  }
  return plan;
}

function applyPlan(app, plan, target) {
  var done = 0, undo, started = false;
  try {
    try {
      undo = app.UndoRecord;
      undo.StartCustomRecord("ThaiFlow");
      started = true;
    } catch (e) { /* Older hosts undo one paragraph at a time. */ }
    plan.items.forEach(function (item) {
      try {
        item.format.Alignment = target;
        if (Number(item.format.Alignment) !== target) {
          item.format.Alignment = item.old;
          throw Error("Unsupported alignment");
        }
        done++;
      } catch (e) { plan.errors++; }
    });
  } finally {
    if (started) { try { undo.EndCustomRecord(); } catch (e) {} }
  }
  return done;
}

function run(app, id, tell, ask) {
  var doc = app.ActiveDocument;
  if (!doc) return tell("เปิดเอกสารใน WPS Writer ก่อน");
  var whole = id === "tfReport";
  var target = id === "tfLeft" ? 0 : 9;
  var plan = scan(whole ? doc.Paragraphs : app.Selection.Paragraphs, whole, target);
  var summary = "ต้องจัด " + plan.items.length + "  •  ตรงตามรูปแบบแล้ว " + plan.ready +
    "\nข้าม " + plan.skipped + "  •  ตรวจไม่ได้ " + plan.errors +
    "\nพบช่องว่างซ้ำใน " + plan.spaces + " ย่อหน้า (คงข้อความเดิม)";
  if (id === "tfCheck" || !plan.items.length) return tell(summary);
  if (doc.ReadOnly) return tell("เอกสารอ่านอย่างเดียว โปรดบันทึกสำเนาก่อน");
  if (whole && !ask(summary + "\n\nจัดเนื้อหาไทยทั้งเอกสารตามรายการนี้หรือไม่?")) return;
  var done = applyPlan(app, plan, target);
  if (whole || plan.errors || plan.skipped) {
    tell("จัดแล้ว " + done + " ย่อหน้า • ข้าม " + plan.skipped +
      " • ผิดพลาด " + plan.errors + (plan.errors ? "\nตรวจสิทธิ์แก้ไขและรุ่นของ WPS" : ""));
  }
}

function OnAction(control) {
  try {
    var host = typeof Application !== "undefined" ? Application : wps.WpsApplication();
    run(host, control.Id, function (s) { alert(s); }, function (s) { return confirm(s); });
  } catch (e) { alert("ThaiFlow เปิดใช้งานไม่ได้\n" + e.message); }
  return true;
}
if (typeof module !== "undefined") module.exports = {run: run};
