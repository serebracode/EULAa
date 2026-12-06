"""Visual-template contracts and executable AppKit schema test; not Word runtime proof."""
from pathlib import Path
import subprocess,tempfile,unittest
from test_native_bridge import BINARY,enc,dec
ROOT=Path(__file__).resolve().parents[1]
def visual_request():
 lines=['LB1','N\tvisual-session','Q\t1','V\t0','B\t'+enc('VF_B,VF_A,VF_A'),'M\t','S\t'+enc('Не настроен')]
 for key,title,multi in [('VF_A','Заказчик','0'),('VF_B','Номер договора','0'),('VF_DOMAIN','Домены сайта','1')]:
  lines.append('F\t'+key+'\t'+enc(title)+'\t\t'+multi)
 lines.append('T\tweb\t'+enc('Веб')+'\t1\t0\t'+enc('VF_DOMAIN'))
 return '\n'.join(lines)
class VisualTests(unittest.TestCase):
 def test_real_native_form_is_driven_by_user_fields_and_selected_blocks(self):
  with tempfile.TemporaryDirectory() as d:
   source=Path(d)/'request';target=Path(d)/'response';source.write_text(visual_request())
   result=subprocess.run([str(BINARY),'--visual-check',str(source),str(target)],capture_output=True,text=True,timeout=20)
   self.assertEqual(result.returncode,0,result.stderr)
   values={p[1]:dec(p[2]) for line in target.read_text().splitlines() if (p:=line.split('\t'))[0]=='F'}
   self.assertEqual(values['VF_A'],'ООО «Пример»')
   self.assertEqual(values['VF_DOMAIN'],'example.by\rstore.example.by')
   self.assertIn('T\tweb\t0',target.read_text())
 def test_field_creation_uses_manager_instead_of_repeated_prompts(self):
  source=(ROOT/'native/vba/STFVisual.bas').read_text()
  function=source.split('Public Sub STF_VisualField()',1)[1].split('End Sub',1)[0]
  self.assertIn('STF_OpenTagManager',function)
  self.assertNotIn('InputBox',function)
  assign=source.split('Public Sub STF_VisualAssign(',1)[1].split('End Sub',1)[0]
  self.assertIn('key = "VF_" & VF_ID()',assign)
  self.assertIn('VF_Catalogue key, title',assign)
 def test_setup_clones_original_and_compilation_uses_a_separate_file(self):
  setup=(ROOT/'native/vba/STFVisual.bas').read_text()
  self.assertIn('FileCopy doc.FullName, target',setup)
  self.assertIn('Set copy = Documents.Open',setup)
  compiler=(ROOT/'native/vba/STFVisualBuild.bas').read_text()
  function=compiler.split('Public Sub STF_VisualCompile(',1)[1].split('End Sub',1)[0]
  self.assertLess(function.index('VB_Clone(source)'),function.index('VB_CompileMarks doc'))
  self.assertIn('VB_Install path, target',function)
 def test_generic_mode_does_not_force_stf_fields_or_format(self):
  editor=(ROOT/'native/vba/STFEditor.bas').read_text()
  self.assertIn('If STF_VisualActive() Then mRequired = ""',editor)
  builder=(ROOT/'native/vba/STFVisualBuild.bas').read_text().split('Public Sub STF_VisualBuild(',1)[1].split('End Sub',1)[0]
  self.assertIn('STF_EditorFieldNeeded(key)',builder)
  self.assertNotIn('STF_FormatOutput',builder)
  self.assertIn('Выберите хотя бы один блок прав',builder)
 def test_missing_and_copied_marks_are_rejected_before_compilation(self):
  source=(ROOT/'native/vba/STFVisual.bas').read_text()
  self.assertIn('If target Is Nothing Then STF_Fail "Потеряна область',source)
  self.assertIn('STF_Contains(seen, control.Tag)',source)
  self.assertIn('Убрать потерянное назначение',source)
  compiler=(ROOT/'native/vba/STFVisualBuild.bas').read_text().split('Private Sub VB_CompileMarks(',1)[1].split('End Sub',1)[0]
  self.assertLess(compiler.index('STF_VisualValidate doc'),compiler.index('target.Text = value'))
 def test_library_order_and_snapshots_are_based_on_document_positions(self):
  source=(ROOT/'native/vba/STFVisualBuild.bas').read_text()
  self.assertIn('Set blocks = VB_BlockOrder(doc)',source)
  self.assertIn('If positions(j) < positions(i)',source)
  self.assertIn('moduleDoc.Content.FormattedText = source.FormattedText',source)
  self.assertIn('"visual.order", CStr(index)',source)
  self.assertIn('"visual-backups"',source)
 def test_context_customization_is_temporary_and_scoped_to_addin(self):
  source=(ROOT/'native/vba/STFVisual.bas').read_text()
  self.assertIn('Application.CustomizationContext = ThisDocument',source)
  self.assertIn('bar.Controls.Add(10, , , , True)',source)
  self.assertIn('Application.CustomizationContext = previous',source)
  self.assertNotIn('NormalTemplate',source)
 def test_word_selftest_preserves_profile_and_checks_linked_occurrences(self):
  source=(ROOT/'native/vba/STFTests.bas').read_text()
  self.assertIn('originalVisual = STF_VisualProfile()',source)
  self.assertIn('STF_VisualSelfTest',source)
  self.assertEqual(source.count('"Visual", "profile", originalVisual'),2)
if __name__=='__main__':unittest.main(verbosity=2)
