from app import agent


def test_list_data_files_returns_supported_files(tmp_path, monkeypatch) -> None:
    (tmp_path / "records.csv").write_text("id,value\n1,10\n", encoding="utf-8")
    (tmp_path / "records.xlsx").touch()
    (tmp_path / "notes.txt").touch()
    monkeypatch.setattr(agent, "DATA_DIR", tmp_path)

    result = agent.list_data_files()

    assert result == {"status": "success", "files": ["records.csv", "records.xlsx"]}


def test_check_data_file_reads_csv(tmp_path, monkeypatch) -> None:
    (tmp_path / "records.csv").write_text(
        "id,value\n1,10\n2,20\n", encoding="utf-8"
    )
    monkeypatch.setattr(agent, "DATA_DIR", tmp_path)

    result = agent.check_data_file("records.csv")

    assert result["status"] == "success"
    assert result["data_rows"] == 2
    assert result["columns"] == ["id", "value"]
