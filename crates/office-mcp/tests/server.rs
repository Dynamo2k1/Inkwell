//! Runs the real server and talks to it over stdin and stdout, the way an
//! MCP client does.

use base64::Engine;
use serde_json::{Value, json};
use std::collections::BTreeSet;
use std::io::{BufRead, BufReader, Write};
use std::path::{Path, PathBuf};
use std::process::{Child, ChildStdin, Command, Stdio};
use std::sync::mpsc::{Receiver, channel};
use std::time::Duration;

struct Client {
    server: Child,
    input: ChildStdin,
    replies: Receiver<Value>,
    last_id: u64,
}

impl Client {
    fn start() -> Self {
        let mut server = Command::new(env!("CARGO_BIN_EXE_office-mcp"))
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .spawn()
            .unwrap();
        let output = BufReader::new(server.stdout.take().unwrap());
        let (sender, replies) = channel();
        std::thread::spawn(move || {
            for line in output.lines().map_while(Result::ok) {
                // Anything else on stdout would break a client.
                let reply = serde_json::from_str(&line).expect("stdout holds only JSON messages");
                if sender.send(reply).is_err() {
                    break;
                }
            }
        });
        let input = server.stdin.take().unwrap();
        let mut client = Self { server, input, replies, last_id: 0 };
        let hello = client.request(
            "initialize",
            json!({
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": { "name": "test", "version": "0" }
            }),
        );
        assert_eq!(hello["result"]["serverInfo"]["name"], "inkwell");
        client.send(json!({ "jsonrpc": "2.0", "method": "notifications/initialized" }));
        client
    }

    fn send(&mut self, message: Value) {
        writeln!(self.input, "{message}").unwrap();
    }

    fn request(&mut self, method: &str, params: Value) -> Value {
        self.last_id += 1;
        let id = self.last_id;
        self.send(json!({ "jsonrpc": "2.0", "id": id, "method": method, "params": params }));
        loop {
            let reply = self.replies.recv_timeout(Duration::from_secs(60)).expect("a reply");
            if reply["id"] == id {
                return reply;
            }
        }
    }

    /// Calls a tool. `Err` holds the message if it reports a failure.
    fn call(&mut self, tool: &str, arguments: Value) -> Result<Value, String> {
        let reply = self.request("tools/call", json!({ "name": tool, "arguments": arguments }));
        let result = &reply["result"];
        let text = result["content"][0]["text"].as_str().unwrap_or_else(|| panic!("{reply}"));
        let content: Value = serde_json::from_str(text).unwrap();
        if result["isError"] == true {
            return Err(content["error"].as_str().unwrap().to_string());
        }
        assert!(content.get("error").is_none(), "an error that isn't marked as one: {content}");
        Ok(content)
    }
}

impl Drop for Client {
    fn drop(&mut self) {
        _ = self.server.kill();
        _ = self.server.wait();
    }
}

fn fixture(name: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures").join(name)
}

fn image() -> String {
    let png = std::fs::read(fixture("tiny_red.png")).unwrap();
    base64::engine::general_purpose::STANDARD.encode(png)
}

const TOOLS: &[&str] = &[
    "docx_append_paragraph",
    "docx_create",
    "docx_insert_image",
    "docx_insert_table",
    "docx_read",
    "docx_replace_text",
    "office_inspect",
    "pptx_add_slide",
    "pptx_create",
    "pptx_insert_image",
    "pptx_insert_table",
    "pptx_read",
    "pptx_replace_text",
    "pptx_set_notes",
    "xlsx_create",
    "xlsx_read",
    "xlsx_write_cells",
];

#[test]
fn lists_every_tool_with_a_description_and_a_plain_schema() {
    let reply = Client::start().request("tools/list", json!({}));
    let tools = reply["result"]["tools"].as_array().unwrap();
    let names: BTreeSet<&str> = tools.iter().map(|t| t["name"].as_str().unwrap()).collect();
    assert_eq!(names, TOOLS.iter().copied().collect());
    for tool in tools {
        assert!(tool["description"].as_str().is_some_and(|d| d.len() > 20), "{tool}");
        assert_eq!(tool["inputSchema"]["type"], "object", "{tool}");
    }
}

#[test]
fn word_tools_build_on_each_other() {
    let dir = tempfile::tempdir().unwrap();
    let path = |name: &str| dir.path().join(name).display().to_string();
    let mut client = Client::start();

    let paragraphs = json!([[{ "text": "Plan for " }, { "text": "2025", "bold": true }]]);
    client.call("docx_create", json!({ "path": path("1.docx"), "paragraphs": paragraphs })).unwrap();
    let runs = json!([{ "text": "Tail & end", "color_hex": "FF0000" }]);
    client
        .call("docx_append_paragraph", json!({ "source": path("1.docx"), "dest": path("2.docx"), "runs": runs, "alignment": "center" }))
        .unwrap();
    client
        .call("docx_insert_table", json!({ "source": path("2.docx"), "dest": path("3.docx"), "rows": [["Region", "Sales"]] }))
        .unwrap();
    client
        .call("docx_insert_image", json!({ "source": path("3.docx"), "dest": path("4.docx"), "image_base64": image(), "format": "png" }))
        .unwrap();
    // The match is split over two runs.
    let replaced = client
        .call("docx_replace_text", json!({ "path": path("4.docx"), "find": "for 2025", "replace": "for 2026" }))
        .unwrap();
    assert_eq!(replaced["replacements"], 1);

    let read = client.call("docx_read", json!({ "path": path("4.docx") })).unwrap().to_string();
    for text in ["Plan for ", "2026", "Tail & end", "Region"] {
        assert!(read.contains(text), "{text} is missing: {read}");
    }
    assert!(!read.contains("2025"), "{read}");
    let parts = client.call("office_inspect", json!({ "path": path("4.docx") })).unwrap().to_string();
    assert!(parts.contains("word/media/"), "{parts}");
}

#[test]
fn excel_tools_build_on_each_other() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("book.xlsx").display().to_string();
    let mut client = Client::start();

    let sheets = json!([{ "name": "Sales", "rows": [[{ "text": "North", "bold": true }, { "number": 12.5 }]] }]);
    client.call("xlsx_create", json!({ "path": path, "sheets": sheets })).unwrap();
    let writes = json!([
        { "sheet_index": 0, "cell_ref": "B1", "number": 99.25 },
        { "sheet_index": 0, "cell_ref": "D7", "text": "far away" },
    ]);
    let written = client.call("xlsx_write_cells", json!({ "path": path, "writes": writes })).unwrap();
    assert_eq!(written["cells_written"], 2, "{written}");

    let read = client.call("xlsx_read", json!({ "path": path })).unwrap().to_string();
    for text in ["Sales", "North", "99.25", "far away"] {
        assert!(read.contains(text), "{text} is missing: {read}");
    }
    assert!(!read.contains("12.5"), "{read}");
}

#[test]
fn powerpoint_tools_build_on_each_other() {
    let dir = tempfile::tempdir().unwrap();
    let path = |name: &str| dir.path().join(name).display().to_string();
    let mut client = Client::start();

    let slides = json!([{ "title": "Results", "bullets": ["Up 10%"], "notes": "old notes" }]);
    client.call("pptx_create", json!({ "path": path("1.pptx"), "slides": slides })).unwrap();
    client
        .call("pptx_add_slide", json!({ "source": path("1.pptx"), "dest": path("2.pptx"), "slide": { "title": "Next steps" } }))
        .unwrap();
    client
        .call("pptx_insert_table", json!({ "source": path("2.pptx"), "dest": path("3.pptx"), "rows": [["Region", "Sales"]] }))
        .unwrap();
    client
        .call("pptx_insert_image", json!({ "source": path("3.pptx"), "dest": path("4.pptx"), "image_base64": image(), "format": "png" }))
        .unwrap();
    client
        .call("pptx_set_notes", json!({ "source": path("4.pptx"), "dest": path("5.pptx"), "slide_index": 1, "notes": "Mention Ana" }))
        .unwrap();
    let replaced = client
        .call("pptx_replace_text", json!({ "path": path("5.pptx"), "find": "Ana", "replace": "Ben" }))
        .unwrap();
    assert_eq!(replaced["replacements"], 1);

    let read = client.call("pptx_read", json!({ "path": path("5.pptx") })).unwrap().to_string();
    for text in ["Results", "Up 10%", "Next steps", "Region", "Mention Ben"] {
        assert!(read.contains(text), "{text} is missing: {read}");
    }
}

#[test]
fn failures_are_reported_and_leave_files_alone() {
    let dir = tempfile::tempdir().unwrap();
    let path = |name: &str| dir.path().join(name).display().to_string();
    let mut client = Client::start();

    assert!(client.call("docx_read", json!({ "path": path("missing.docx") })).is_err());

    std::fs::write(path("taken.docx"), "mine").unwrap();
    let template = fixture("docx_default_template.docx").display().to_string();
    for (tool, arguments) in [
        ("docx_create", json!({ "path": path("taken.docx"), "paragraphs": [] })),
        ("docx_insert_table", json!({ "source": template, "dest": path("taken.docx"), "rows": [["a"]] })),
        ("docx_replace_text", json!({ "path": path("taken.docx"), "find": "m", "replace": "n" })),
    ] {
        assert!(client.call(tool, arguments).is_err(), "{tool}");
        assert_eq!(std::fs::read(path("taken.docx")).unwrap(), b"mine", "{tool}");
    }

    let bad_image = json!({ "source": template, "dest": path("new.docx"), "image_base64": "%%%", "format": "png" });
    assert!(client.call("docx_insert_image", bad_image).is_err());
    assert!(!Path::new(&path("new.docx")).exists());

    // The server is still there after all that.
    client.call("docx_read", json!({ "path": template })).unwrap();
}
