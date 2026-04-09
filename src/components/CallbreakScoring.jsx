import React, { useState, useEffect } from "react";
import {
    Container,
    Row,
    Col,
    Card,
    Form,
    Button,
    Table,
    Image,
    Modal,
    OverlayTrigger,
    Tooltip,
} from "react-bootstrap";
import "bootstrap/dist/css/bootstrap.min.css";
// import * as XLSX from "xlsx";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx-js-style";
import NavBar from "./Navbar";
import { ToastContainer, toast } from 'react-toastify';
import 'react-toastify/dist/ReactToastify.css';


const defaultPlayers = ["Player 1", "Player 2", "Player 3", "Player 4"];

export default function CallbreakScoring() {
    const [players, setPlayers] = useState(defaultPlayers);
    const [customNames, setCustomNames] = useState([...defaultPlayers]);
    const [namesConfirmed, setNamesConfirmed] = useState(false);

    const [calls, setCalls] = useState(Array(4).fill(2));
    const [wins, setWins] = useState(Array(4).fill(0));
    const [scores, setScores] = useState(Array(4).fill(0));
    const [history, setHistory] = useState([]);
    const [maxGames, setMaxGames] = useState(5);

    const [theme, setTheme] = useState('light');

    useEffect(() => {
        document.body.setAttribute('data-bs-theme', theme);
    }, [theme]);

    const toggleTheme = () => {
        setTheme(theme === 'light' ? 'dark' : 'light');
    };

    const [pendingStartGame, setPendingStartGame] = useState(false);
    const [pendingLockCall, setPendingLockCall] = useState(false);
    const [lockIndex, setLockIndex] = useState(null);
    const [pendingDeleteRound, setPendingDeleteRound] = useState(false);
    const [deleteIndex, setDeleteIndex] = useState(null);
    const [pendingSubmitRound, setPendingSubmitRound] = useState(false);
    const [pendingEditPlayer, setPendingEditPlayer] = useState(false);
    const [editIndex, setEditIndex] = useState(null);
    const [editName, setEditName] = useState('');
    const [pendingLockAll, setPendingLockAll] = useState(false);
    const [minCalls, setMinCalls] = useState(2);
    const [showSettingsModal, setShowSettingsModal] = useState(false);
    const [showReleaseNotes, setShowReleaseNotes] = useState(false);
    const [showRules, setShowRules] = useState(false);

    const getAvatarUrl = (name) =>
        `https://ui-avatars.com/api/?name=${encodeURIComponent(name)}&background=random&size=32`;

    const exportToExcel = () => {
        const now = new Date();
        const dateStr = now.toISOString().split("T")[0];
        const timeStr = now.toTimeString().split(" ")[0].replace(/:/g, "-");

        const fileName = `CallBreak_${dateStr}_${timeStr}.xlsx`;
        const sheetName = dateStr;

        const wb = XLSX.utils.book_new();
        // const ws: XLSX.WorkSheet = {};
        const ws = XLSX.utils.aoa_to_sheet([]);
        ws['!sheetViews'] = [{ showGridLines: false }];


        const headerRow1 = ["Round"];
        const headerRow2 = [""];

        players.forEach((player) => {
            headerRow1.push(player, "", "");
            headerRow2.push("Call", "Win", "Score");
        });

        const data = [headerRow1, headerRow2];

        // Round data
        history.forEach((round, index) => {
            const row = [index + 1];
            players.forEach((player) => {
                row.push(round.calls[player], round.wins[player], round.scores[player]);
            });
            data.push(row);
        });


        // Final scores
        const finalScoreRow = ["Final"];
        players.forEach((_, index) => {
            finalScoreRow.push("", "", scores[index]);
        });
        data.push(finalScoreRow);

        // Write to worksheet
        XLSX.utils.sheet_add_aoa(ws, data);

        // Add borders to the entire table
        for (let R = 0; R < data.length; ++R) {
            for (let C = 0; C < data[R].length; ++C) {
                const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
                const cell = ws[cellAddress];

                if (cell) {
                    cell.s = {
                        ...(cell.s || {}),
                        border: {
                            top: { style: "thin", color: { rgb: "000000" } },
                            bottom: { style: "thin", color: { rgb: "000000" } },
                            left: { style: "thin", color: { rgb: "000000" } },
                            right: { style: "thin", color: { rgb: "000000" } },
                        },
                    };
                }
            }
        }


        // Merge headers
        // const merges: XLSX.Range[] = [];
        const merges = [];
        players.forEach((_, i) => {
            merges.push({
                s: { r: 0, c: 1 + i * 3 },
                e: { r: 0, c: 1 + i * 3 + 2 },
            });
        });
        merges.push({ s: { r: 0, c: 0 }, e: { r: 1, c: 0 } });
        ws["!merges"] = merges;

        // Column widths
        ws["!cols"] = [{ wch: 10 }, ...players.flatMap(() => [{ wch: 8 }, { wch: 8 }, { wch: 10 }])];

        // Styling header cells
        for (let R = 0; R <= 1; ++R) {
            for (let C = 0; C < data[R].length; ++C) {
                const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
                const cell = ws[cellAddress];

                if (cell) {
                    cell.s = {
                        fill: {
                            fgColor: { rgb: R === 0 ? "B8CCE4" : "DCE6F1" },
                        },
                        font: {
                            bold: true,
                            color: { rgb: "000000" },
                        },
                        border: {
                            top: { style: "thin", color: { rgb: "000000" } },
                            bottom: { style: "thin", color: { rgb: "000000" } },
                            left: { style: "thin", color: { rgb: "000000" } },
                            right: { style: "thin", color: { rgb: "000000" } },
                        },
                        alignment: {
                            horizontal: "center",
                            vertical: "center",
                        },
                    };
                }
            }
        }

        // Style the final score row (last row)
        const finalRowIndex = data.length - 1;
        for (let C = 0; C < data[finalRowIndex].length; ++C) {
            const cellAddress = XLSX.utils.encode_cell({ r: finalRowIndex, c: C });
            const cell = ws[cellAddress];

            if (cell) {
                cell.s = {
                    fill: {
                        fgColor: { rgb: "FFF2CC" }, // light yellow
                    },
                    font: {
                        bold: true,
                        color: { rgb: "000000" },
                    },
                    border: {
                        top: { style: "thin", color: { rgb: "000000" } },
                        bottom: { style: "thin", color: { rgb: "000000" } },
                        left: { style: "thin", color: { rgb: "000000" } },
                        right: { style: "thin", color: { rgb: "000000" } },
                    },
                    alignment: {
                        horizontal: "center",
                        vertical: "center",
                    },
                };
            }
        }


        XLSX.utils.book_append_sheet(wb, ws, sheetName);

        const buffer = XLSX.write(wb, { bookType: "xlsx", type: "array" });

        const blob = new Blob([buffer], {
            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });

        saveAs(blob, fileName);
    };






    const handleNameChange = (index, value) => {
        const updated = [...customNames];
        updated[index] = value;
        setCustomNames(updated);
    };

    const confirmNames = () => {
        setPendingStartGame(true);
    };

    const [round, setRound] = useState(1);
    const [roundData, setRoundData] = useState([]);

    const [lockedCalls, setLockedCalls] = useState({}); // e.g., { 0: true, 2: true }

    const lockCalls = (index) => {
        setLockIndex(index);
        setPendingLockCall(true);
    };

    const editPlayer = (index) => {
        setEditIndex(index);
        setEditName(players[index]);
        setPendingEditPlayer(true);
    };

    const lockAllCalls = () => {
        setPendingLockAll(true);
    };



    const resetGame = () => {
        if (window.confirm("Are you sure you want to reset the game?")) {
            setScores(Array(players.length).fill(0));
            setHistory([]);
            setCalls(Array(players.length).fill(minCalls));
            setRound(1);
            setRoundData([]);
            // Don't reset players or customNames — keep player names
        }
    };

    const resetRound = () => {
        setCalls(Array(players.length).fill(minCalls));
        setWins(Array(players.length).fill(0));
        setRoundData([]);
        setLockedCalls({});
        // Don't reset players or customNames — keep player names
    };

    // const handleDeleteHistoryRow = (idx) => {
    //  history.splice(idx, 1);
    //  setHistory(history);
    // };

    // const handleDeleteHistoryRow = (idx) => {
    //     if (window.confirm("Are you sure you want to delete the round?")) {
    //         const updatedHistory = [...history]; // make a shallow copy
    //         console.log("updatedHistory before splice: ", updatedHistory)
    //         updatedHistory.splice(idx, 1);       // remove the item
    //         console.log("updatedHistory after splice: ", updatedHistory)
    //         setHistory(updatedHistory);          // update state with new array
    //     }
    // };

    const handleDeleteHistoryRow = (idx) => {
        setDeleteIndex(idx);
        setPendingDeleteRound(true);
    };


    const handleCallChange = (index, value) => {
        const updated = [...calls];
        updated[index] = parseInt(value);
        setCalls(updated);
    };


    const handleWinChange = (index, value) => {
        const updated = [...wins];
        updated[index] = parseInt(value);
        setWins(updated);
    };
    function sumArray(arr) {
        return arr.reduce((sum, num) => sum + num, 0);
    }
    const calculateScores = () => {
        setPendingSubmitRound(true);
    };

    const getRankings = () => {
        return [...players]
            .map((name, i) => ({ name, score: scores[i] }))
            .sort((a, b) => b.score - a.score);
    };

    const setRankings = (updatedHistory) => {
        updatedHistory.forEach(entry => {
            setCalls(entry.calls);
            setScores(entry.scores);
            setWins(entry.wins);
        });
    };


    const getLiveScores = () => {
        return [...players]
            .map((name, i) => ({ name, score: scores[i] }));
    };

    if (!namesConfirmed) {
        return (
            <Container className="my-5">
                <Row className="align-items-center mb-5">
                    <Col>
                        <h2 className="text-uppercase" style={{ fontWeight: '800' }}> {/*<img src="./playing-cards.png" height={50} width={50} alt="Card"></img>*/} Call break Scoreboard {/*<img src="./playing-cards.png" height={50} width={50} alt="Card"></img>*/}</h2>
                    </Col>
                    <Col xs="auto" className="d-flex align-items-center">
                        <Form.Check
                            type="switch"
                            id="theme-switch-setup"
                            label={theme === 'light' ? 'Dark Mode' : 'Light Mode'}
                            checked={theme === 'dark'}
                            onChange={toggleTheme}
                            className="me-3"
                        />
                        <OverlayTrigger placement="top" overlay={<Tooltip>Settings</Tooltip>}>
                            <i className="fa fa-cog" style={{ cursor: "pointer" }} onClick={() => setShowSettingsModal(true)}></i>
                        </OverlayTrigger>
                    </Col>
                </Row>
                <span style={{ cursor: "pointer" }} onClick={() => setShowReleaseNotes(true)}><i className="fa fa-flag"></i> Version: 1.0.0</span>
                <Row className="mt-4">
                    {customNames.map((name, idx) => (
                        <Col md={3} sm={6} xs={12} key={idx} className="mb-3">
                            <Card className="text-center">
                                <Card.Body>
                                    <Image
                                        src={`https://ui-avatars.com/api/?name=${encodeURIComponent(
                                            name
                                        )}&background=random&size=64`}
                                        roundedCircle
                                        className="mb-3"
                                    />
                                    <Form.Control
                                        className="border"
                                        type="text"
                                        placeholder={`Player ${idx + 1}`}
                                        value={name}
                                        onChange={(e) => handleNameChange(idx, e.target.value)}
                                    />
                                </Card.Body>
                            </Card>
                        </Col>
                    ))}
                </Row>
                <div className="text-center mt-3">
                    <Button variant="primary" onClick={confirmNames}>
                        Start Game
                    </Button>
                </div>
                <Modal show={pendingStartGame} onHide={() => setPendingStartGame(false)}>
                    <Modal.Header closeButton>
                        <Modal.Title>Confirm Start Game</Modal.Title>
                    </Modal.Header>
                    <Modal.Body>
                        Are you sure you want to start the game?
                    </Modal.Body>
                    <Modal.Footer>
                        <Button variant="secondary" onClick={() => setPendingStartGame(false)}>
                            Cancel
                        </Button>
                        <Button variant="primary" onClick={() => {
                            setPendingStartGame(false);
                            setPlayers(customNames.map((n) => n.trim() || "Player"));
                            setNamesConfirmed(true);
                            setScores(Array(customNames.length).fill(0));
                            setHistory([]);
                            setCalls(Array(customNames.length).fill(minCalls));
                            setRound(1);
                            setRoundData([]);
                            // Don't reset players or customNames — keep player names
                        }}>
                            Start Game
                        </Button>
                    </Modal.Footer>
                </Modal>
                <Modal show={showSettingsModal} onHide={() => setShowSettingsModal(false)}>
                    <Modal.Header closeButton>
                        <Modal.Title>Settings</Modal.Title>
                    </Modal.Header>
                    <Modal.Body>
                        <Form.Group>
                            <Form.Label>Minimum Calls</Form.Label>
                            <Form.Select
                                value={minCalls}
                                onChange={(e) => setMinCalls(Number(e.target.value))}
                            >
                                <option value={0}>0</option>
                                <option value={1}>1</option>
                                <option value={2}>2</option>
                            </Form.Select>
                            <Form.Text className="text-muted">
                                Set the minimum number of calls that players must make.
                            </Form.Text>
                        </Form.Group>
                    </Modal.Body>
                    <Modal.Footer>
                        <Button variant="secondary" onClick={() => setShowSettingsModal(false)}>
                            Cancel
                        </Button>
                        <Button variant="primary" onClick={() => setShowSettingsModal(false)}>
                            Submit
                        </Button>
                    </Modal.Footer>
                </Modal>
            </Container>
        );
    }

    const gameOver = history.length >= maxGames;
    const rankings = getRankings();
    const liveScores = getLiveScores();

    return (
        <>
            <Container className="my-4">
                <Row className="align-items-center mb-5">
                    <Col>
                        <h2 className="text-uppercase" style={{ fontWeight: '800' }}> {/*<img src="./playing-cards.png" height={50} width={50} alt="Card"></img>*/} Call break Scoreboard {/*<img src="./playing-cards.png" height={50} width={50} alt="Card"></img>*/}</h2>
                    </Col>
                    <Col xs="auto">
                        <Form.Check
                            type="switch"
                            id="theme-switch-main"
                            label={theme === 'light' ? 'Dark Mode' : 'Light Mode'}
                            checked={theme === 'dark'}
                            onChange={toggleTheme}
                        />
                    </Col>
                </Row>
                <span style={{ cursor: "pointer" }} onClick={() => setShowReleaseNotes(true)}><i className="fa fa-flag"></i> Version: 1.0.0</span>
                <OverlayTrigger placement="top" overlay={<Tooltip>Game Rules</Tooltip>}>
                    <i className="fa fa-book ms-3" style={{ cursor: "pointer" }} onClick={() => setShowRules(true)}></i>
                </OverlayTrigger>

                <Row className="mb-3">
                    <Col>
                        <h4 className="mb-3">Number of Games to Play</h4>

                        <Form.Control
                            type="number"
                            min={1}
                            value={maxGames}
                            onChange={(e) => setMaxGames(parseInt(e.target.value))}
                        />
                    </Col>
                </Row>

                {!gameOver && (
                    <>
                        <h4>Current Round</h4>
                        <p className="text-success">Round {history.length + 1} of {maxGames}</p>
                        <Row className="mb-3">
                            {players.map((p, i) => (
                                <Col key={i} md={2} className="mb-2 d-flex">
                                    <Card className="w-100 h-100">
                                        <Card.Body>
                                            <div className="d-flex justify-content-between align-items-top">
                                                <div>
                                                    <Card.Title className="d-flex align-items-center gap-2">
                                                        <Image src={getAvatarUrl(p)} roundedCircle />
                                                    </Card.Title>
                                                </div>
                                                <div>
                                                    <OverlayTrigger placement="top" overlay={<Tooltip>Edit Name</Tooltip>}>
                                                        <i
                                                            className="fa fa-pencil text-secondary me-3"
                                                            style={{ cursor: "pointer" }}
                                                            onClick={() => editPlayer(i)}
                                                        ></i>
                                                    </OverlayTrigger>
                                                    {lockedCalls[i] ? (
                                                        <i
                                                            className="fa fa-lock text-danger"
                                                            style={{ opacity: 0.5 }}
                                                        ></i>
                                                    ) : (
                                                        <OverlayTrigger placement="top" overlay={<Tooltip>Lock Call</Tooltip>}>
                                                            <i
                                                                className="fa fa-lock text-secondary"
                                                                style={{ cursor: "pointer" }}
                                                                onClick={() => lockCalls(i)}
                                                            ></i>
                                                        </OverlayTrigger>
                                                    )}
                                                </div>
                                            </div>
                                            <Form.Label className="fw-bold">Calls</Form.Label>
                                            <Form.Select
                                                value={calls[i]}
                                                onChange={(e) => handleCallChange(i, e.target.value)}
                                                disabled={lockedCalls[i]}
                                            >
                                                {[...Array(14 - minCalls)].map((_, idx) => (
                                                    <option key={idx + minCalls} value={idx + minCalls}>
                                                        {idx + minCalls}
                                                    </option>
                                                ))}
                                            </Form.Select>
                                            <Form.Label className="mt-2 fw-bold">Wins</Form.Label>
                                            <Form.Control
                                                type="number"
                                                min={0}
                                                value={wins[i]}
                                                onChange={(e) => handleWinChange(i, e.target.value)}
                                            />
                                        </Card.Body>
                                    </Card>
                                </Col>
                            ))}

                            <Col md={4} className="mb-2 d-flex">
                                <Card className="w-100 h-100">
                                    <table className="table table-bordered mb-0" style={{ borderRadius: "10px", overflow: "hidden" }}>
                                        <thead className="table-dark">
                                            <tr>
                                                <th className="p-2">Rank</th>
                                                <th className="p-2">Player</th>
                                                <th className="p-2">Score</th>
                                                {/* <th className="p-2">Extra</th> */}
                                            </tr>
                                        </thead>
                                        <tbody>
                                            {rankings.map((r, i) => (
                                                <tr key={i}>
                                                    <td>{i + 1}</td>
                                                    <td className="d-flex align-items-center">
                                                        <Image src={getAvatarUrl(r.name)} roundedCircle width={30} height={30} /> &nbsp;
                                                        {r.name}
                                                    </td>
                                                    <td className="text-center" align="right">
                                                        {r.score}
                                                    </td>
                                                    {/* <td></td> */}
                                                </tr>
                                            ))}
                                        </tbody>
                                    </table>
                                </Card>
                            </Col>
                        </Row>

                        <div className="text-center mb-4">
                            <Button variant="secondary" onClick={lockAllCalls} className="me-2" disabled={players.every((_, i) => lockedCalls[i])}>
                                Lock All Calls
                            </Button>
                            <Button variant="primary" onClick={calculateScores}>
                                Submit Round
                            </Button>
                        </div>
                    </>
                )}

                <h4>Game History</h4>
                <Table striped bordered responsive className="text-center">
                    <thead>
                        <tr>
                            <th style={{ alignContent: "center" }}>Game</th>
                            {players.map((p) => (
                                <th key={p} colSpan={3} className="text-center">
                                    <div className="d-flex flex-column align-items-center">
                                        <Image src={getAvatarUrl(p)} roundedCircle className="mb-1" />
                                        {p}
                                    </div>
                                </th>
                            ))}

                            <th style={{ alignContent: "center" }} colSpan={2}>Action</th>
                        </tr>
                        <tr>
                            <th></th>
                            {players.map((p) => (
                                <React.Fragment key={p}>
                                    <th>Call</th>
                                    <th>Win</th>
                                    <th>Score</th>
                                </React.Fragment>
                            ))}
                            <th></th>
                        </tr>
                    </thead>
                    <tbody>
                        {history.map((round, idx) => {
                            // const maxScore = Math.max(...players.map((p) => round.scores[p]));
                            // const minScore = Math.min(...players.map((p) => round.scores[p]));
                            const isLastRow = idx === history.length - 1;
                            return (
                                <tr key={idx}>
                                    <td>{idx + 1}</td>
                                    {players.map((p) => {
                                        // const isWinner = round.scores[p] === maxScore;
                                        // const isLoser = round.scores[p] === minScore;
                                        return (
                                            <React.Fragment key={p}>
                                                <td>{round.calls[p]}</td>
                                                <td>{round.wins[p]}</td>
                                                <td className="text-center">
                                                    {round.scores[p]}
                                                    {/* {isWinner ? "🏆" : isLoser ? "😞" : ""} */}
                                                </td>
                                            </React.Fragment>
                                        );
                                    })}
                                    <td>
                                        <i onClick={() => handleDeleteHistoryRow(idx)} className="text-danger fa fa-trash" style={{ cursor: "pointer" }}></i>
                                    </td>
                                </tr>
                            );
                        })}
                    </tbody>
                </Table>

                {gameOver && (() => {
                    const maxScore = Math.max(...rankings.map(r => r.score));
                    const minScore = Math.min(...rankings.map(r => r.score));

                    return (
                        <>
                            <h4 className="mt-4 text-center">Final Scores</h4>
                            <Table bordered>
                                <thead>
                                    <tr>
                                        <th>Rank</th>
                                        <th>Player</th>
                                        <th>Total Score</th>
                                    </tr>
                                </thead>
                                <tbody>
                                    {rankings.map((r, i) => {
                                        const isWinner = r.score === maxScore;
                                        const isLoser = r.score === minScore;

                                        return (
                                            <tr key={i}>
                                                <td>{i + 1}</td>
                                                <td className="d-flex align-items-center gap-2">
                                                    <Image src={getAvatarUrl(r.name)} roundedCircle />
                                                    {r.name}
                                                </td>
                                                <td className="text-center">
                                                    {r.score}
                                                    {isWinner ? " 🏆" : isLoser ? " 😞" : ""}
                                                </td>
                                            </tr>
                                        );
                                    })}
                                </tbody>
                            </Table>

                            <Button variant="warning" className="me-2" onClick={() => setNamesConfirmed(false)}>
                                Back to Start
                            </Button>

                            <div className="text-center mt-3">
                                <Button variant="success" onClick={exportToExcel} className="me-2">
                                    Export to Excel
                                </Button>
                                <Button variant="outline-danger" onClick={resetGame}>
                                    Reset Game
                                </Button>
                            </div>
                        </>
                    );
                })()}
            </Container>
            <Modal show={pendingLockCall} onHide={() => setPendingLockCall(false)}>
                <Modal.Header closeButton>
                    <Modal.Title>Confirm Lock Call</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    Are you sure you want to lock the call for {players[lockIndex]}?
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setPendingLockCall(false)}>
                        Cancel
                    </Button>
                    <Button variant="primary" onClick={() => {
                        setPendingLockCall(false);
                        setLockedCalls((prev) => ({ ...prev, [lockIndex]: true }));
                    }}>
                        Lock Call
                    </Button>
                </Modal.Footer>
            </Modal>
            <Modal show={pendingDeleteRound} onHide={() => setPendingDeleteRound(false)}>
                <Modal.Header closeButton>
                    <Modal.Title>Confirm Delete Round</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    Are you sure you want to delete round {deleteIndex + 1}?
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setPendingDeleteRound(false)}>
                        Cancel
                    </Button>
                    <Button variant="danger" onClick={() => {
                        setPendingDeleteRound(false);
                        const updatedHistory = [...history];
                        updatedHistory.splice(deleteIndex, 1);

                        // Recalculate total scores from updatedHistory
                        const newScores = Array(players.length).fill(0);

                        updatedHistory.forEach((round) => {
                            players.forEach((player, i) => {
                                const call = round.calls[player];
                                const win = round.wins[player];

                                let score = 0;
                                if (win < call) score = -call * 10;
                                else if (win - call > 2) score = -call * 10;
                                else if (call >= 7 && win >= 7) score = call * 2 * 10 + (win - call);
                                else score = 10 * call + (win - call);

                                newScores[i] += score;
                            });
                        });

                        setHistory(updatedHistory);
                        setScores(newScores);
                    }}>
                        Delete Round
                    </Button>
                </Modal.Footer>
            </Modal>
            <Modal show={pendingSubmitRound} onHide={() => setPendingSubmitRound(false)}>
                <Modal.Header closeButton>
                    <Modal.Title>Confirm Submit Round</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    Are you sure you want to submit the round?
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setPendingSubmitRound(false)}>
                        Cancel
                    </Button>
                    <Button variant="primary" onClick={() => {
                        setPendingSubmitRound(false);
                        let sum = sumArray(wins);

                        if (sum !== 13) {
                            console.log("Sum of win Array:", sum);
                            toast.error("Calls do not add up to 13. Please recheck!");
                            return;
                        }

                        const newScores = calls.map((call, i) => {
                            const win = wins[i];
                            if (win < call) return -call * 10;
                            if (win - call > 2) return -call * 10;
                            if (call >= 7 && win >= 7) return call * 2 * 10 + (win - call);
                            return 10 * call + (win - call);
                        });

                        const newHistory = {
                            calls: Object.fromEntries(players.map((p, i) => [p, calls[i]])),
                            wins: Object.fromEntries(players.map((p, i) => [p, wins[i]])),
                            scores: Object.fromEntries(players.map((p, i) => [p, newScores[i]])),
                        };

                        setScores(scores.map((s, i) => s + newScores[i]));
                        setHistory([...history, newHistory]);
                        resetRound();
                    }}>
                        Submit Round
                    </Button>
                </Modal.Footer>
            </Modal>
            <Modal show={pendingLockAll} onHide={() => setPendingLockAll(false)}>
                <Modal.Header closeButton>
                    <Modal.Title>Confirm Lock All Calls</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    Are you sure you want to lock all calls? This action cannot be undone.
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setPendingLockAll(false)}>
                        Cancel
                    </Button>
                    <Button variant="warning" onClick={() => {
                        setPendingLockAll(false);
                        const allLocked = Object.fromEntries(Array.from({ length: players.length }, (_, i) => [i, true]));
                        setLockedCalls(allLocked);
                    }}>
                        Lock All Calls
                    </Button>
                </Modal.Footer>
            </Modal>
            <Modal show={pendingEditPlayer} onHide={() => setPendingEditPlayer(false)}>
                <Modal.Header closeButton>
                    <Modal.Title>Edit Player Name</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    <Form.Group>
                        <Form.Label>New Name</Form.Label>
                        <Form.Control
                            type="text"
                            value={editName}
                            onChange={(e) => setEditName(e.target.value)}
                        />
                    </Form.Group>
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setPendingEditPlayer(false)}>
                        Cancel
                    </Button>
                    <Button variant="primary" onClick={() => {
                        setPendingEditPlayer(false);
                        const oldName = players[editIndex];
                        const newName = editName.trim() || oldName;
                        if (newName === oldName) return;

                        // Update players
                        const updatedPlayers = [...players];
                        updatedPlayers[editIndex] = newName;
                        setPlayers(updatedPlayers);

                        // Update customNames
                        const updatedCustomNames = [...customNames];
                        updatedCustomNames[editIndex] = newName;
                        setCustomNames(updatedCustomNames);

                        // Update history keys
                        const updatedHistory = history.map(round => {
                            const newCalls = {};
                            const newWins = {};
                            const newScores = {};
                            for (let key in round.calls) {
                                if (key === oldName) {
                                    newCalls[newName] = round.calls[key];
                                    newWins[newName] = round.wins[key];
                                    newScores[newName] = round.scores[key];
                                } else {
                                    newCalls[key] = round.calls[key];
                                    newWins[key] = round.wins[key];
                                    newScores[key] = round.scores[key];
                                }
                            }
                            return { calls: newCalls, wins: newWins, scores: newScores };
                        });
                        setHistory(updatedHistory);
                    }}>
                        Rename Player
                    </Button>
                </Modal.Footer>
            </Modal>
            <Modal show={showReleaseNotes} onHide={() => setShowReleaseNotes(false)} size="lg">
                <Modal.Header closeButton>
                    <Modal.Title>Release Notes - Version 1.0.0</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    <h5>What's New in Version 1.0.0</h5>
                    <ul>
                        <li><strong>Dark Mode Toggle:</strong> Switch between light and dark themes for better visibility in different environments.</li>
                        <li><strong>Enhanced Confirmations:</strong> All critical actions (start game, lock calls, delete rounds, submit rounds) now use Bootstrap modals instead of browser alerts for a smoother experience.</li>
                        <li><strong>Player Management:</strong> Edit player names mid-game with confirmation modals. Names are updated across the scoreboard and history.</li>
                        <li><strong>Lock All Calls:</strong> Quickly lock all player calls at once with a single button and confirmation.</li>
                        <li><strong>Improved UI:</strong> Better button colors, tooltips on icons, and responsive design.</li>
                        <li><strong>Error Handling:</strong> Toast notifications for validation errors (e.g., wins not summing to 13).</li>
                        <li><strong>Settings Configuration:</strong> Added a settings icon beside the dark mode toggle to configure game settings before starting.</li>
                        <li><strong>Minimum Calls Setting:</strong> Players can now set the minimum number of calls allowed for bids (default: 2), making the game customizable.</li>
                        <li><strong>Game Rules on Start:</strong> Clicking "Start Game" now shows the game rules modal by default, with an option to proceed to start the game.</li>
                        <li><strong>Improved Setup Flow:</strong> Enhanced user experience with better modal sequences for settings and game initiation.</li>
                    </ul>
                    <h5>Bug Fixes</h5>
                    <ul>
                        <li>Fixed duplicate confirmation alerts in round submission.</li>
                        <li>Improved score recalculation when deleting rounds.</li>
                        <li>Ensured consistent state management across themes and actions.</li>
                    </ul>
                    <p><em>Thank you for using Callbreak Scoreboard!</em></p>
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setShowReleaseNotes(false)}>
                        Close
                    </Button>
                </Modal.Footer>
            </Modal>
            <Modal show={showRules} onHide={() => setShowRules(false)} size="lg">
                <Modal.Header closeButton>
                    <Modal.Title>Callbreak Game Rules</Modal.Title>
                </Modal.Header>
                <Modal.Body>
                    <h5>Objective</h5>
                    <p>Callbreak is a trick-taking card game for 4 players. The goal is to win the number of tricks you called (bid) and score points accordingly.</p>

                    <h5>Basic Rules</h5>
                    <ul>
                        <li>Each round, players are dealt 13 cards.</li>
                        <li>Players bid (call) how many tricks they think they can win (2-13).</li>
                        <li>The total calls from all players must sum to 13.</li>
                        <li>Play proceeds with each player following suit if possible, or playing a trump card.</li>
                        <li>The player who wins the trick leads the next one.</li>
                    </ul>

                    <h5>Scoring System</h5>
                    <p>Scores are calculated per round based on calls and actual wins:</p>
                    <ul>
                        <li><strong>If wins &lt; calls:</strong> Score = -calls × 10 (penalty for underperforming).</li>
                        <li><strong>If wins - calls &gt; 2:</strong> Score = -calls × 10 (penalty for overperforming too much).</li>
                        <li><strong>If calls ≥ 7 and wins ≥ 7:</strong> Score = calls × 20 + (wins - calls) (bonus for high bids).</li>
                        <li><strong>Otherwise:</strong> Score = calls × 10 + (wins - calls) (standard scoring).</li>
                    </ul>
                    <p><em>Note: Wins must always sum to 13 across all players.</em></p>

                    <h5>Game Flow</h5>
                    <ul>
                        <li>Enter player names, set the minimum calls(optional) and start the game.</li>
                        <li>Set the number of rounds to play.</li>
                        <li>Players can update the maximum rounds to play during the current game, if needed.</li>
                        <li>For each round: Enter calls, lock them, play, enter wins, submit scores.</li>
                        <li>View history, rankings, and final scores.</li>
                        <li>Export results or reset for a new game.</li>
                    </ul>

                    <h5>Tips</h5>
                    <ul>
                        <li>Lock calls to prevent accidental changes.</li>
                        <li>Use "Lock All Calls" for quick finalization.</li>
                        <li>Edit player names if needed during the game.</li>
                        <li>Ensure wins add up to 13 before submitting.</li>
                    </ul>
                </Modal.Body>
                <Modal.Footer>
                    <Button variant="secondary" onClick={() => setShowRules(false)}>
                        Close
                    </Button>
                </Modal.Footer>
            </Modal>
            <ToastContainer />
        </>
    );
}
