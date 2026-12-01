using System;
using System.Linq;
using ExcelAI.UI.Help;
using ExcelAI.UI.ViewModels;
using Xunit;

namespace ExcelAI.Tests
{
    public class SopTests
    {
        [Fact]
        public void Every_tool_page_has_an_sop_with_steps()
        {
            var covered = SopLibrary.All.Select(s => s.Page).ToHashSet();
            var missing = Enum.GetValues(typeof(Page)).Cast<Page>().Where(p => p != Page.Sop && !covered.Contains(p)).ToList();
            Assert.Empty(missing);
            foreach (var s in SopLibrary.All)
            {
                Assert.False(string.IsNullOrWhiteSpace(s.Title));
                Assert.False(string.IsNullOrWhiteSpace(s.Purpose), s.Id);
                Assert.False(string.IsNullOrWhiteSpace(s.Output), s.Id);
                Assert.True(s.Steps.Length >= 3, s.Id);
                Assert.Contains(s.Module, SopLibrary.Modules);
            }
            Assert.Equal(SopLibrary.All.Count, SopLibrary.All.Select(s => s.Id).Distinct().Count());
        }

        [Fact]
        public void Sop_documents_list_every_sop()
        {
            var md = SopLibrary.ToMarkdown();
            var html = SopViewModel.ToHtml(SopLibrary.All);
            foreach (var s in SopLibrary.All)
            {
                Assert.Contains("### " + s.Title, md);
                Assert.Contains("id=\"" + s.Id + "\"", html);
            }
            Assert.Contains("1. Click Excel AI > Payroll", SopLibrary.All.First(s => s.Id == "payroll").ToText());
        }
    }
}
