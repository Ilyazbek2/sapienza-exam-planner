import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

D = dt.date
OUT = "/mnt/project-files/sapienza-study/Sapienza_Exam_Study_Plan_2027.xlsx"

# ---------------------------------------------------------------- courses
COURSES = {
    "FDS": dict(name="Fundamentals of Data Science", cfu=9, prof="Matteo Cinelli (2026/27 exam list)",
                exam=D(2027, 1, 20), backup=D(2027, 2, 19), book_by="15 Jan (20 Jan) / 15 Feb (19 Feb)",
                color="DDEBF7"),
    "OMDS": dict(name="Optimization Methods for Data Science", cfu=6, prof="Laura Palagi",
                 exam=D(2027, 1, 27), backup=D(2027, 2, 12), book_by="22 Jan (27 Jan) / 7 Feb (12 Feb)",
                 color="E2EFDA"),
    "AMDM": dict(name="Algorithmic Methods of Data Mining and Laboratory", cfu=9,
                 prof="Aris Anagnostopoulos + Siciliano",
                 exam=D(2027, 2, 5), backup=None, book_by="Check InfoStud (date not posted yet)",
                 color="FFF2CC"),
    "FSL": dict(name="Fundamentals of Statistical Learning (I 9 CFU + II 3 CFU)", cfu=12,
                prof="Pierpaolo Brutti (FSL I)", exam=None, backup=None,
                book_by="Year-long course: exam after semester 2 (June/July)", color="FCE4D6"),
}

# ---------------------------------------------------------------- session queues
# (type, topic, what to do, output, resource)
L = "Learn"; P = "Practice"; X = "Past exam"; R = "Review"; J = "Project/HW"


def learn(topic, focus, res):
    return (L, topic, f"Chat lesson: I quiz you first (5 recall Qs), then explain {focus}. You solve 3 exam-style problems; I correct. End with 5 flashcards.", "Notes page + 5 flashcards", res)


def drill(topic, focus, res):
    return (P, topic, f"Problem drill on {focus}: 4-6 exam-style questions, closed book, then fix every mistake in the MISTAKE LOG.", "Solved set + mistakes logged", res)


ISLP = "ISLP (free, statlearning.com) + course slides"
BISHOP = "Bishop PRML (free PDF) + course slides"
NETSCI = "Barabási, Network Science (free online) + slides"
FDSQ = [
    ("Setup", "FDS: rules + practical part", "Read the 2026/27 FDS page + Moodle: confirm exam format, assignment/project deadlines, groups. Paste the syllabus into chat so I align the plan.", "Exam rules written in START HERE", "Course page / Moodle / InfoStud"),
    learn("Linear regression", "OLS, normal equations, MSE loss, gradient of the loss, polynomial features", ISLP),
    drill("Linear regression", "deriving OLS, computing a gradient-descent step by hand, interpreting coefficients", ISLP),
    learn("Logistic regression", "sigmoid, log-likelihood / cross-entropy, decision boundary, softmax for multiclass", ISLP),
    drill("Logistic regression", "gradient of cross-entropy, decision boundaries, probabilities by hand", ISLP),
    (J, "Assignments / project", "Work on the FDS practical part (assignment or group project). Bring code or errors to chat; I review it.", "Commit/progress on assignment", "Your group repo"),
    learn("Generative classifiers", "Gaussian discriminant analysis (LDA/QDA) and Naive Bayes, generative vs discriminative", BISHOP),
    learn("Optimization for ML", "gradient descent, learning rate, SGD and mini-batches, momentum, convergence intuition", "Goodfellow DL book ch.4/8 (free) + slides"),
    learn("Bias-variance + model selection", "bias-variance decomposition, overfitting, train/val/test, k-fold cross-validation", ISLP),
    learn("Regularization", "ridge (L2) and lasso (L1): closed forms, geometry, effect on bias/variance", ISLP),
    drill("Regression + classification + regularization", "mixed exam questions on topics 1-5", ISLP),
    (J, "Assignments / project", "Practical part: finish the next assignment milestone. Remember: you must pass the practical part to sit the written exam (past years' rule).", "Milestone done", "Your group repo"),
    learn("Evaluation metrics", "confusion matrix, precision/recall/F1, ROC-AUC, class imbalance", "scikit-learn docs + slides"),
    learn("Clustering", "k-means (objective, Lloyd steps, init), GMM + EM, hierarchical clustering", BISHOP),
    drill("Clustering", "run k-means / EM iterations by hand on small data", BISHOP),
    learn("PCA", "variance maximization, eigen-decomposition / SVD, explained variance, reconstruction", BISHOP),
    drill("PCA + dimensionality reduction", "compute PCs of a 2x2 covariance, projections, choosing k", BISHOP),
    learn("Neural networks 1", "perceptron, MLP, activations, forward pass, backpropagation on a tiny network", "Goodfellow DL book ch.6 (free) + slides"),
    drill("Backpropagation", "backprop by hand on a 2-layer net, vanishing gradients, init", "Goodfellow ch.6"),
    learn("CNNs", "convolution, padding/stride, pooling, parameter counts, receptive field", "CS231n notes (free) + slides"),
    learn("Transformers / attention (if in slides)", "self-attention, Q/K/V, positional encodings, multimodal idea", "Slides + 'Illustrated Transformer'"),
    (J, "Assignments / project", "Project: results, report and presentation prep. I can do a mock Q&A on your project.", "Report/slides draft", "Your group repo"),
    learn("Complex networks 1", "degree distribution, paths, clustering coefficient, small-world, scale-free", NETSCI),
    learn("Complex networks 2", "Erdős-Rényi, Watts-Strogatz, Barabási-Albert models; community detection (modularity, Louvain)", NETSCI),
    drill("Networks", "compute degree, clustering coeff, modularity by hand on small graphs", NETSCI),
    (X, "Past exam #1 (timed)", "Timed full past/mock exam. Paste questions or ask me for a mock in the official format. Grade it, log mistakes.", "Score + mistake log", "Past exams (Moodle/course site) or my mock"),
    (R, "Weak-topic repair", "Redo the 2 weakest topics from the MISTAKE LOG with fresh problems.", "Confidence ↑", "Mistake log"),
    (X, "Past exam #2 (timed)", "Second timed exam. Target: +10% vs exam #1.", "Score + mistake log", "Past exams / my mock"),
    (R, "Formula + derivation sheet", "Build a 2-page sheet of every derivation (OLS, logistic grad, EM, PCA, backprop). Explain each to me out loud.", "2-page sheet", "Your notes"),
    (X, "Past exam #3 (timed)", "Third timed exam, exam conditions.", "Score + mistake log", "Past exams / my mock"),
    (R, "Oral-style rapid fire", "I ask 25 rapid questions across the whole syllabus; you answer in 1-2 lines.", "List of gaps", "Chat"),
    (X, "Past exam #4 (timed)", "Fourth timed exam.", "Score", "Past exams / my mock"),
]

OMDSQ = [
    ("Setup", "OMDS: rules + project", "Check Palagi's 2026/27 page: written exam format, project (if any) and deadline. Paste syllabus into chat.", "Exam rules written in START HERE", "Course page / Moodle"),
    learn("The learning problem", "empirical risk minimization, VC-dimension bound, under/overfitting, hyperparameters, k-fold CV", "Palagi slides"),
    learn("Unconstrained optimality", "gradient, Hessian, convexity, 1st/2nd-order optimality conditions, stationary points", "Grippo & Sciandrone / Nocedal-Wright ch.2 + slides"),
    drill("Optimality conditions", "check convexity, find and classify stationary points", "Slides + exercises"),
    learn("Gradient method + line search", "steepest descent, Armijo rule, fixed step, convergence results", "Nocedal-Wright ch.3 + slides"),
    learn("Perceptron", "linear separability, perceptron algorithm, convergence theorem and limits", "Slides"),
    learn("MLP training", "non-convex training, backprop, batch vs online/mini-batch, momentum, early stopping", "Slides + Bishop ch.5"),
    drill("MLP + gradient methods", "write one GD/SGD iteration, backprop on tiny net, theory questions", "Slides"),
    learn("Decomposition + RBF networks", "two-block decomposition, extreme learning; RBF networks with supervised/unsupervised centers", "Slides"),
    (J, "Project / implementation", "Implement MLP (and/or RBF) training in Python with scipy.optimize; I review your code and convergence plots.", "Working notebook", "Your repo"),
    learn("Constrained optimization", "Lagrangian, KKT conditions, constraint qualifications", "Boyd & Vandenberghe ch.5 (free) + slides"),
    drill("KKT", "solve small KKT systems by hand", "Boyd ch.5 exercises"),
    learn("Duality", "Lagrangian duality, weak/strong duality, Wolfe dual for convex QP", "Boyd ch.5 + slides"),
    learn("Linear SVM", "hard/soft margin primal QP, deriving the dual, support vectors, role of C", "Burges SVM tutorial (free) + slides"),
    drill("SVM derivations", "derive the SVM dual and KKT from scratch, closed book", "Slides"),
    learn("Kernels + nonlinear SVM", "kernel trick, valid kernels (Mercer), RBF/polynomial kernels", "Burges tutorial + slides"),
    learn("SVM algorithms", "SMO / MVP decomposition, working-set selection, Frank-Wolfe", "Slides"),
    (J, "Project / implementation", "Implement SVM dual (cvxopt) + SMO/MVP; compare times and accuracy. I review.", "Working notebook", "Your repo"),
    learn("Multiclass + clustering", "one-vs-one / one-vs-all SVM; minimum sum-of-squares clustering, k-means as optimization", "Slides"),
    learn("Comparing algorithms", "comparing methods from optimization and learning viewpoints; practical use", "Slides"),
    (X, "Past exam #1 (timed)", "Timed past/mock written exam. Grade + mistake log.", "Score + mistake log", "Past exams or my mock"),
    (R, "Derivation sheet", "Write from memory: KKT, Wolfe dual, SVM dual, Armijo, backprop. Explain each to me.", "1-page sheet", "Your notes"),
    (X, "Past exam #2 (timed)", "Second timed exam.", "Score", "Past exams / my mock"),
    (R, "Weak-topic repair", "Redo weakest topics from the MISTAKE LOG.", "Confidence ↑", "Mistake log"),
    (X, "Past exam #3 (timed)", "Third timed exam, exam conditions.", "Score", "Past exams / my mock"),
    (R, "Rapid-fire theory", "25 theory questions in chat (definitions + theorem statements).", "Gaps list", "Chat"),
]

MMDS = "Leskovec-Rajaraman-Ullman, MMDS (free, mmds.org)"
IIR = "Manning et al., Intro to Information Retrieval (free)"
AMDMQ = [
    ("Setup", "AMDM: rules + homework", "Check the 2026/27 course page/Moodle: written exam date, homework deadlines and how they count. Tell me the exam date so I can reshuffle.", "Rules + date in START HERE", "Course page / InfoStud"),
    (J, "Homework", "Work the current AMDM homework. Bring code/questions to chat for review (no copying, I explain).", "Homework progress", "GitHub group repo"),
    learn("Algorithms + complexity", "big-O, sorting, hashing, BFS/DFS, reasoning about running time", "Kleinberg-Tardos ch.2-3 + slides"),
    learn("Search engines 1", "crawling, inverted index, Boolean retrieval, query processing", IIR + " ch.1-2"),
    learn("Search engines 2", "tf-idf, vector space model, cosine similarity, evaluation (precision/recall)", IIR + " ch.6-8"),
    drill("Information retrieval", "build an inverted index and tf-idf scores by hand", IIR),
    learn("Similarity search", "Jaccard, shingling, MinHash signatures", MMDS + " ch.3"),
    learn("LSH", "banding technique, S-curve, choosing b and r", MMDS + " ch.3"),
    drill("MinHash + LSH", "compute MinHash and LSH probabilities by hand", MMDS + " ch.3"),
    (J, "Homework", "Next AMDM homework milestone.", "Homework progress", "GitHub group repo"),
    learn("Clustering", "k-means, k-means++, hierarchical, BFR/CURE ideas, evaluation", MMDS + " ch.7"),
    learn("Frequent itemsets", "support/confidence, Apriori, association rules, PCY", MMDS + " ch.6"),
    drill("Itemsets + clustering", "Apriori passes and k-means steps by hand", MMDS),
    learn("Link analysis", "PageRank (random surfer, power iteration, teleport, spider traps), HITS", MMDS + " ch.5"),
    drill("PageRank", "compute PageRank iterations on small graphs", MMDS + " ch.5"),
    learn("Graph mining", "communities, modularity, spectral clustering, betweenness", MMDS + " ch.10"),
    learn("Streams", "sampling, Bloom filters, Flajolet-Martin, DGIM", MMDS + " ch.4"),
    learn("Recommenders + SVD", "content-based, collaborative filtering, latent factors / SVD", MMDS + " ch.9, 11"),
    (J, "Homework", "Finish / polish homework and README (also portfolio proof).", "Homework submitted", "GitHub group repo"),
    (X, "Past exam #1 (timed)", "Timed past/mock written exam. Grade + mistake log.", "Score + mistake log", "Past exams (course site) or my mock"),
    (R, "Weak-topic repair", "Redo weakest topics from the MISTAKE LOG.", "Confidence ↑", "Mistake log"),
    (X, "Past exam #2 (timed)", "Second timed exam.", "Score", "Past exams / my mock"),
    (R, "Algorithm design questions", "Exam-style 'design an algorithm + analyse complexity' questions with me.", "3 solved designs", "Chat"),
    (X, "Past exam #3 (timed)", "Third timed exam, exam conditions.", "Score", "Past exams / my mock"),
]

ALLST = "Wasserman, All of Statistics + course slides"
FSLQ = [
    ("Setup", "FSL: rules + homework", "Confirm how FSL I/II are examined (homework, project, written) and dates. Paste the syllabus to chat.", "Rules in START HERE", "Course page / Moodle"),
    learn("Probability toolkit", "random variables, common distributions, expectation/variance, LLN, CLT", ALLST + " ch.1-5"),
    learn("Likelihood + MLE", "statistical models, likelihood, MLE, Fisher information, bias/variance/MSE", ALLST + " ch.9"),
    drill("Estimation", "derive MLEs and their variance for standard models", ALLST),
    learn("Confidence intervals", "pivotal quantities, Wald intervals, interpretation", ALLST + " ch.6, 9"),
    learn("Hypothesis tests", "p-values, power, Neyman-Pearson, LRT, multiple testing", ALLST + " ch.10"),
    (J, "Homework (R)", "Work on the FSL homework in R; I review code and statistics.", "Homework progress", "RStudio"),
    learn("Nonparametrics", "ECDF, KS test, kernel density estimation", ALLST + " ch.7, 20"),
    learn("Bootstrap", "nonparametric/parametric bootstrap, bootstrap CIs", ALLST + " ch.8"),
    learn("Monte Carlo", "simulation, Monte Carlo integration, importance sampling", ALLST + " ch.24"),
    drill("Bootstrap + Monte Carlo in R", "code a bootstrap CI and an MC estimate in R", "R"),
    learn("Bayesian basics", "prior, posterior, conjugacy, credible intervals", "Hoff, First Course in Bayesian Stats"),
    learn("MCMC", "Metropolis-Hastings, Gibbs, diagnostics (trace, R-hat, ESS)", "Hoff / McElreath"),
    (J, "Homework (R/Stan)", "Homework / mini-project progress.", "Progress", "RStudio"),
    learn("Regression, statistically", "linear model inference: standard errors, t-tests on coefficients, diagnostics", "ISLP ch.3 + Wasserman ch.13"),
    learn("Model checking + comparison", "posterior predictive checks, information criteria (AIC, DIC, WAIC), cross-validation", "McElreath ch.7"),
    learn("Stan / JAGS lab", "writing a model in Stan or JAGS, running chains, reading the output", "Stan docs + McElreath"),
    learn("Hierarchical models", "partial pooling, random effects, shrinkage", "Hoff ch.8 / McElreath ch.13"),
]

QUEUES = {"FDS": list(FDSQ), "OMDS": list(OMDSQ), "AMDM": list(AMDMQ), "FSL": list(FSLQ)}
COUNTERS = {k: 0 for k in QUEUES}
FALLBACK_N = {k: 0 for k in QUEUES}


REVISIT = {c: [(t[1], t[2]) for t in q if t[0] == L] for c, q in QUEUES.items()}
for c in REVISIT:  # pull the focus text out of the learn() sentence
    REVISIT[c] = [(tp, txt.split("then explain ")[1].split(". You solve")[0]) for tp, txt in REVISIT[c]]
MOCKNO = {"FDS": 4, "OMDS": 3, "AMDM": 3, "FSL": 0}


def next_session(c):
    COUNTERS[c] += 1
    sid = f"{c}-{COUNTERS[c]:02d}"
    if QUEUES[c]:
        t = QUEUES[c].pop(0)
    else:
        n = FALLBACK_N[c]; FALLBACK_N[c] += 1
        if c != "FSL" and n % 3 == 2:
            MOCKNO[c] += 1
            t = (X, f"Mock exam #{MOCKNO[c]} (timed)", "Ask me for a fresh mock in the official format (or use the next past paper). Timed, then grade + MISTAKE LOG.", "Score in MOCK SCORES", "Past exams / my mock")
        else:
            topics = REVISIT[c]
            tp, focus = topics[(n - n // 3 if c != "FSL" else n) % len(topics)]
            if c == "FSL":
                t = (P, f"Problem set: {tp}", f"Consolidation: 5 harder problems on {focus}, plus one R snippet. I check each answer.", "Solved set", "All of Statistics exercises + R")
            else:
                t = (R, f"Revisit: {tp}", f"Exam-level re-do of {focus}: closed-book summary from memory, then 5 hard exam questions with me. Skip if confidence is already 5 and pick your weakest topic instead.", "Confidence ↑", "Mistake log + slides")
    return sid, c, *t


# ---------------------------------------------------------------- day plan
def special(d):
    s = {
        D(2026, 12, 25): ("REST", "Rest day", "Christmas. No study. Sleep, walk, recharge.", "Energy", "—"),
        D(2027, 1, 1): ("REST", "Rest day", "New Year. No study.", "Energy", "—"),
    }
    return s.get(d)


def slots_for(d):
    """Return list of course codes (or tokens) for this date."""
    wd = d.weekday()  # 0 Mon
    if special(d):
        return ["REST"]
    if d == D(2026, 12, 16):
        return ["SETUP", "FDS"]
    if d <= D(2026, 12, 22):  # last week of lectures
        pat = {3: ["OMDS", "AMDM"], 4: ["FDS", "FSL"], 5: ["FDS", "OMDS", "AMDM"], 6: ["WEEKLY", "OMDS"],
               0: ["FDS", "AMDM"], 1: ["OMDS", "FSL"], 2: ["FDS", "OMDS"]}
        return pat[wd]
    if d <= D(2027, 1, 3):  # foundation pass (holidays)
        if d in (D(2026, 12, 24), D(2026, 12, 31)):
            return ["FDS", "OMDS"]
        if wd == 6:
            return ["WEEKLY", "FDS", "OMDS"]
        rot = [["FDS", "OMDS", "AMDM"], ["FDS", "OMDS", "FSL"], ["OMDS", "FDS", "AMDM"]]
        return rot[d.toordinal() % 3]
    if d <= D(2027, 1, 19):  # FDS sprint
        if d == D(2027, 1, 19):
            return ["FDS-EVE", "OMDS"]
        if wd == 6:
            return ["WEEKLY", "FDS", "OMDS"]
        extra = "AMDM" if d.toordinal() % 3 else "FSL"
        return ["FDS", "FDS", "OMDS", extra]
    if d == D(2027, 1, 20):
        return ["FDS-EXAM", "OMDS"]
    if d <= D(2027, 1, 26):  # OMDS sprint
        if d == D(2027, 1, 26):
            return ["OMDS-EVE", "AMDM"]
        if wd == 6:
            return ["WEEKLY", "OMDS", "OMDS"]
        return ["OMDS", "OMDS", "OMDS", "AMDM"]
    if d == D(2027, 1, 27):
        return ["OMDS-EXAM", "AMDM"]
    if d <= D(2027, 2, 4):  # AMDM sprint
        if d == D(2027, 2, 4):
            return ["AMDM-EVE", "FSL"]
        if wd == 6:
            return ["WEEKLY", "AMDM", "AMDM"]
        return ["AMDM", "AMDM", "AMDM", "FSL"]
    if d == D(2027, 2, 5):
        return ["AMDM-EXAM"]
    # buffer weeks: retakes + FSL
    if d in (D(2027, 2, 6), D(2027, 2, 7)):
        return ["REST"] if d == D(2027, 2, 6) else ["WEEKLY", "FSL"]
    if d <= D(2027, 2, 11):
        return ["BUFFER-OMDS", "FSL", "FSL"]
    if d == D(2027, 2, 12):
        return ["OMDS-BACKUP", "FSL"]
    if d <= D(2027, 2, 18):
        if wd == 6:
            return ["WEEKLY", "FSL"]
        return ["BUFFER-FDS", "FSL", "FSL"]
    if d == D(2027, 2, 19):
        return ["FDS-BACKUP", "FSL"]
    if d == D(2027, 2, 21):
        return ["WEEKLY", "SEM2"]
    return ["FSL", "FSL"]


BUF = {}


def token_row(tok, d):
    if tok == "REST":
        return ("—", "—", *special(d)) if special(d) else ("—", "—", "REST", "Rest day", "Rest after the exam. No study.", "Energy", "—")
    if tok == "SETUP":
        return ("SETUP-01", "ALL", "Setup", "Exam logistics", "1) InfoStud: book FDS 20 Jan (open until 15 Jan) and OMDS 27 Jan (until 22 Jan). 2) Find AMDM + FSL exam dates and type them in START HERE. 3) Download slides + past exams for all 4 courses into one folder. 4) Write down all homework/project deadlines.", "Dates + bookings done", "InfoStud, course pages, Moodle")
    if tok == "WEEKLY":
        return ("WEEK", "ALL", "Review", "Weekly review", "Sunday ritual: (1) update Done + confidence, (2) re-quiz every MISTAKE LOG item from this week, (3) tell me what slipped so I rebalance next week.", "Plan adjusted", "This file")
    if tok == "SEM2":
        return ("SEM2", "ALL", "Review", "Semester 2 kickoff", "Semester 2 starts 22 Feb. Bring the new course list; we extend this plan (FSL continues).", "New plan", "Course page")
    c, kind = tok.split("-")
    if c == "BUFFER":
        BUF[kind] = BUF.get(kind, 0) + 1
        return (f"{kind}-B{BUF[kind]}", kind, "Review", f"Retake buffer ({kind})", f"If {kind} not yet passed: timed mock + weak-topic repair for the backup date. If passed: use this slot for FSL.", "Ready for backup date", "Mistake log")
    nm = COURSES[c]["name"]
    if kind == "EXAM":
        return (f"{c}-EXAM", c, "EXAM", f"🎯 EXAM: {nm}", "Exam day. Light breakfast, arrive 30 min early, ID + student card. After: write down what was asked (helps the backup session).", "Exam done", "—")
    if kind == "BACKUP":
        return (f"{c}-EXAM2", c, "EXAM", f"Backup exam date: {nm}", "Only if you skipped/failed the first date or want a better grade. Otherwise: FSL day.", "—", "—")
    if kind == "EVE":
        return (f"{c}-EVE", c, "Review", "Exam eve", "Light day: read your 2-page sheet, 20 rapid-fire questions with me, pack documents, sleep 8 h. No new topics.", "Calm + ready", "Your sheet")
    if kind == "OMDS" or kind == "FDS":
        pass
    if c == "BUFFER":
        cc = kind
        return (f"{cc}-B", cc, "Review", f"Retake buffer ({cc})", f"If {cc} not yet passed: timed mock + weak-topic repair for the backup date. If passed: switch this slot to FSL.", "Ready for backup date", "Mistake log")
    raise ValueError(tok)


START = D(2026, 12, 16)
END = D(2027, 2, 21)
rows = []
d = START
while d <= END:
    for tok in slots_for(d):
        if tok in QUEUES:
            sid, c, typ, topic, todo, out, res = next_session(tok)
        else:
            sid, c, typ, topic, todo, out, res = token_row(tok, d)
        hrs = 0 if typ == "REST" else (3 if typ == "EXAM" else 1.5)
        if c == "ALL" and typ in ("Review", "Setup"):
            hrs = 1
        rows.append([d, d.strftime("%a"), c, sid, typ, topic, todo, out, res, hrs])
    d += dt.timedelta(days=1)

# phase label
def phase(d):
    if d <= D(2026, 12, 22): return "1 Lectures end"
    if d <= D(2027, 1, 3): return "2 Foundation pass"
    if d <= D(2027, 1, 20): return "3 FDS sprint"
    if d <= D(2027, 1, 27): return "4 OMDS sprint"
    if d <= D(2027, 2, 5): return "5 AMDM sprint"
    return "6 Backup dates + FSL"

# ---------------------------------------------------------------- styles
NAVY = "1F3864"
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HFONT = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
HFILL = PatternFill("solid", fgColor=NAVY)
YELLOW = PatternFill("solid", fgColor="FFF9C4")
WRAP = Alignment(wrap_text=True, vertical="top")
TITLE = Font(bold=True, size=18, color=NAVY)
SUB = Font(italic=True, size=10, color="595959")


def header(ws, r, cols, widths=None):
    for i, h in enumerate(cols, 1):
        c = ws.cell(row=r, column=i, value=h)
        c.font = HFONT; c.fill = HFILL; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = BORDER
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


wb = Workbook()

# ================================================================ START HERE
ws = wb.active; ws.title = "START HERE"
ws.sheet_view.showGridLines = False
ws["A1"] = "🎓 Sapienza MSc Data Science — Winter Exam Plan 2027"; ws["A1"].font = TITLE
ws["A2"] = "Only your 4 first-year courses. 16 Dec 2026 → 21 Feb 2027. Yellow cells = you fill."; ws["A2"].font = SUB

ws["A4"] = "HOW TO STUDY WITH ME IN CHAT"; ws["A4"].font = Font(bold=True, size=13, color=NAVY)
how = [
    "1. Open DAILY PLAN. Today's rows are highlighted gold.",
    "2. In the chat, type the session code, e.g.  Start FDS-03  — I run the session: recall quiz → explanation → exam-style problems → flashcards.",
    "3. Paste your slides, a past exam, or a homework question any time: I align the session to YOUR professor's material.",
    "4. When finished: type 1 in Done and rate Confidence 1-5. Every mistake goes in MISTAKE LOG.",
    "5. Sunday: type  Weekly review  in chat. I re-quiz your mistakes and rebalance next week.",
    "6. Bad day? Do one 25-minute block of the first session. Never skip two days in a row.",
]
for i, t in enumerate(how):
    ws.cell(row=5 + i, column=1, value=t).alignment = Alignment(wrap_text=False)

r0 = 12
ws.cell(row=r0, column=1, value="EXAM CALENDAR").font = Font(bold=True, size=13, color=NAVY)
header(ws, r0 + 1, ["Code", "Course", "CFU", "Lecturer", "Exam date (1st)", "Days left", "Backup date", "Booking (InfoStud)", "Booked? (Y)", "Grade", "Status", "Plan progress"],
       [10, 44, 6, 30, 14, 10, 14, 34, 11, 9, 13, 13])
for i, (code, c) in enumerate(COURSES.items()):
    r = r0 + 2 + i
    vals = [code, c["name"], c["cfu"], c["prof"], c["exam"], None, c["backup"], c["book_by"], None, None, None, None]
    for j, v in enumerate(vals, 1):
        cell = ws.cell(row=r, column=j, value=v); cell.border = BORDER; cell.alignment = WRAP
        cell.fill = PatternFill("solid", fgColor=c["color"])
    for col in (5, 7):
        ws.cell(row=r, column=col).number_format = "ddd dd mmm yyyy"
    ws.cell(row=r, column=5).fill = YELLOW
    ws.cell(row=r, column=9).fill = YELLOW
    ws.cell(row=r, column=10).fill = YELLOW
    ws.cell(row=r, column=6, value=f'=IF(E{r}="","June/July",MAX(0,E{r}-TODAY()))')
    ws.cell(row=r, column=11, value=f'=IF(J{r}="","⏳ Not yet",IF(J{r}>=18,"✅ Passed","❌ Retake"))')
    ws.cell(row=r, column=12, value=f"=IFERROR(COUNTIFS('DAILY PLAN'!$C:$C,A{r},'DAILY PLAN'!$K:$K,1)/COUNTIFS('DAILY PLAN'!$C:$C,A{r},'DAILY PLAN'!$J:$J,\">0\"),0)")
    ws.cell(row=r, column=12).number_format = "0%"
ws.cell(row=r0 + 2 + 2, column=5).comment = None
rn = r0 + 6
ws.cell(row=rn, column=1, value="AMDM date is a planning target (5 Feb), not official: the 2026/27 exam list did not show AMDM or FSL yet. Type the real date in yellow and tell me in chat; I will reshuffle the plan.").font = Font(italic=True, color="C00000")

r1 = rn + 2
ws.cell(row=r1, column=1, value="KEY DATES (Sapienza 2026/27 calendar)").font = Font(bold=True, size=13, color=NAVY)
kd = [("Last day of semester-1 lessons", D(2026, 12, 22)), ("Winter exam session opens", D(2027, 1, 7)),
      ("FDS booking closes (20 Jan exam)", D(2027, 1, 15)), ("OMDS booking closes (27 Jan exam)", D(2027, 1, 22)),
      ("Winter exam session ends", D(2027, 2, 19)), ("Semester 2 lessons start", D(2027, 2, 22))]
for i, (k, v) in enumerate(kd):
    ws.cell(row=r1 + 1 + i, column=1, value=k)
    c = ws.cell(row=r1 + 1 + i, column=5, value=v); c.number_format = "ddd dd mmm yyyy"

r2 = r1 + 8
ws.cell(row=r2, column=1, value="WHY THIS ORDER").font = Font(bold=True, size=13, color=NAVY)
why = [
    "FDS first (20 Jan) → OMDS one week later (27 Jan) → AMDM after (target 5 Feb). Each exam gets a final 'sprint' of 6-16 days.",
    "Before the sprints, every course gets a full 'foundation pass' (16 Dec - 3 Jan), so nothing is learned for the first time in January.",
    "FSL is a year-long 12-CFU course examined after semester 2: 1-2 sessions a week now keep you current; it takes over after the winter exams.",
    "Backup dates (OMDS 12 Feb, FDS 19 Feb) are built in as a safety net: if you pass first time, those slots become FSL time.",
    "Method: active recall + spaced review + timed past exams (from 'Make It Stick', already in your master plan).",
]
for i, t in enumerate(why):
    ws.cell(row=r2 + 1 + i, column=1, value="• " + t)

r3 = r2 + 7
ws.cell(row=r3, column=1, value="SOURCES (checked 16 Dec 2026)").font = Font(bold=True, size=13, color=NAVY)
src = [
    "Exam dates FDS + OMDS: Sapienza Data Science exams page — corsidilaurea.uniroma1.it/en/course/33519/attendance/exams",
    "Academic calendar 2026/27 (lessons end 22 Dec, session 7 Jan-19 Feb, sem-2 from 22 Feb): Sapienza faculty calendar PDF (i3s.web.uniroma1.it)",
    "First-year course list + CFU: corsidilaurea.uniroma1.it/en/timeview/2026/33519/attendance/lessons-plan",
    "OMDS syllabus (NN, SVM, KKT, decomposition, project + written exam): OMDS 24-25 page, sites.google.com/uniroma1.it/veronica-piccialli/teaching/omds-24-25",
    "FDS syllabus + past exam rules (theory written 50% + practical 50%, practical must be passed first): sites.google.com/di.uniroma1.it/fds-2023-2024",
    "AMDM 2026/27 lecturers + HW1 (HackerRank Python/algorithms): student repos github.com/GianmariaRomano/ADML-Homework, github.com/hermelaasfaw60/adm-homework1",
    "The official 2026/27 syllabus pages were still 'being updated' when checked. Paste your professor's slide list in chat and I will align topics.",
]
for i, t in enumerate(src):
    ws.cell(row=r3 + 1 + i, column=1, value="• " + t).font = Font(size=9, color="595959")
ws.column_dimensions["A"].width = 12

# ================================================================ DAILY PLAN
dp = wb.create_sheet("DAILY PLAN")
dp.sheet_view.showGridLines = False
dp["A1"] = "📅 DAILY PLAN — one row = one ~90-min session. In chat type: Start <Session>"; dp["A1"].font = Font(bold=True, size=14, color=NAVY)
dp["A2"] = "Gold = today · Green = done · Red = exam. Fill Done (1) and Confidence (1-5)."; dp["A2"].font = SUB
cols = ["Date", "Day", "Course", "Session (type in chat)", "Type", "Topic", "What we do", "Output", "Resource", "Plan h", "Done (1)", "Confidence 1-5", "Phase", "Status"]
header(dp, 3, cols, [12, 6, 8, 14, 11, 30, 70, 24, 34, 7, 8, 11, 18, 11])
for i, rr in enumerate(rows):
    r = 4 + i
    vals = rr + [None, None, phase(rr[0])]
    for j, v in enumerate(vals, 1):
        c = dp.cell(row=r, column=j, value=v); c.border = BORDER; c.alignment = WRAP
    dp.cell(row=r, column=1).number_format = "dd mmm yy"
    code = rr[2]
    if code in COURSES:
        dp.cell(row=r, column=3).fill = PatternFill("solid", fgColor=COURSES[code]["color"])
        dp.cell(row=r, column=4).fill = PatternFill("solid", fgColor=COURSES[code]["color"])
    dp.cell(row=r, column=4).font = Font(bold=True)
    dp.cell(row=r, column=11).fill = YELLOW
    dp.cell(row=r, column=12).fill = YELLOW
    dp.cell(row=r, column=14, value=f'=IF(J{r}=0,"😴 Rest",IF(K{r}=1,"✅ Done",IF(A{r}<TODAY(),"⚠️ Late",IF(A{r}=TODAY(),"▶ Today","⏳ Next"))))')
last = 3 + len(rows)
dp.freeze_panes = "E4"
dp.auto_filter.ref = f"A3:N{last}"
rng = f"A4:N{last}"
dp.conditional_formatting.add(rng, FormulaRule(formula=['$E4="EXAM"'], fill=PatternFill("solid", fgColor="F8CBAD"), font=Font(bold=True, color="9C0006")))
dp.conditional_formatting.add(rng, FormulaRule(formula=["$K4=1"], fill=PatternFill("solid", fgColor="C6EFCE")))
dp.conditional_formatting.add(rng, FormulaRule(formula=["$A4=TODAY()"], fill=PatternFill("solid", fgColor="FFE699")))
dv = DataValidation(type="whole", operator="between", formula1="0", formula2="1", allow_blank=True); dp.add_data_validation(dv); dv.add(f"K4:K{last}")
dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="5", allow_blank=True); dp.add_data_validation(dv2); dv2.add(f"L4:L{last}")

# ================================================================ COURSE GUIDES
cg = wb.create_sheet("COURSE GUIDES")
cg.sheet_view.showGridLines = False
cg["A1"] = "📘 COURSE GUIDES — what is examined, how, and what to use"; cg["A1"].font = Font(bold=True, size=14, color=NAVY)
header(cg, 3, ["Course", "Exam format (verify on your course page)", "Core topics (exam priority order)", "Best resources", "Past-exam strategy", "Common traps"], [10, 42, 60, 44, 44, 40])
guides = [
    ("FDS",
     "Past years: written theory exam + practical part (Python/PyTorch assignments 2/3 + group project & presentation 1/3), weighted 50/50. You had to PASS the practical part before the written exam; a pass stayed valid for a year. Groups of 3-5. 2026/27 lecturer on the exam list: Matteo Cinelli — check whether complex networks are now examined.",
     "1 Regression (OLS, GD) · 2 Logistic regression/softmax · 3 Bias-variance, CV, regularization · 4 Clustering (k-means, GMM/EM) · 5 PCA · 6 Neural nets + backprop · 7 CNNs · 8 Generative classifiers · 9 Metrics · 10 Complex networks (degree, clustering coeff, ER/WS/BA, modularity) · 11 Transformers (if in slides)",
     "ISLP (free) · Bishop PRML (free PDF) · Goodfellow Deep Learning (free) · CS231n notes · Barabási Network Science (free) · scikit-learn + PyTorch docs",
     "From 4 Jan: one timed past/mock paper every 2-3 days. Re-derive every formula you lose points on. Final week: 3 full papers under exam time.",
     "Losing marks on derivations (gradients, EM, PCA); missing the practical-part deadline; not knowing parameter counts for CNNs."),
    ("OMDS",
     "Past years: written theory exam (sometimes split with a midterm) + practical project implementing ML training algorithms in Python. Confirm the 2026/27 rules with Prof. Palagi's page.",
     "1 Learning problem (ERM, VC bound, CV) · 2 Optimality conditions · 3 Gradient method + Armijo · 4 Perceptron · 5 MLP training, backprop, SGD, early stopping · 6 Decomposition + RBF nets · 7 KKT · 8 Wolfe duality · 9 SVM primal/dual · 10 Kernels · 11 SMO/MVP, Frank-Wolfe · 12 Multiclass SVM, MSSC clustering",
     "Palagi's slides (main source) · Grippo & Sciandrone, Methods of Nonlinear Optimization · Nocedal & Wright · Boyd & Vandenberghe ch.5 (free) · Burges SVM tutorial (free)",
     "Theory exams reward exact statements: memorise definitions + theorem hypotheses, and practise deriving the SVM dual and KKT closed-book until it takes <10 min.",
     "Stating a convergence result without its assumptions; mixing up primal/dual variables; vague answers on why decomposition works."),
    ("AMDM",
     "Past years: group homeworks (Python, GitHub, several during the semester) + written exam with algorithmic/problem questions. 2026/27: Anagnostopoulos + Siciliano. Exam date not yet on the list — check InfoStud.",
     "1 Algorithms + complexity · 2 Search engines: inverted index, tf-idf, cosine · 3 Similarity: Jaccard, shingling, MinHash · 4 LSH · 5 Clustering · 6 Frequent itemsets/Apriori · 7 PageRank + HITS · 8 Graph mining/communities · 9 Streams (Bloom, FM) · 10 Recommenders + SVD",
     "Mining of Massive Datasets (free, mmds.org) + its Stanford CS246 videos · Manning, Intro to Information Retrieval (free) · Kleinberg & Tardos · aris.me course pages (past years)",
     "Every MMDS chapter has end-of-section exercises: they are very close to exam style. Do them by hand, then past papers in the final 8 days.",
     "Computing LSH probabilities wrong; PageRank with dead ends; not stating the running time of an algorithm you design."),
    ("FSL",
     "Year-long 12 CFU (FSL I 9 + FSL II 3) over both semesters → examined after semester 2 (June/July). Past years: R homework + project/report with Bayesian & frequentist methods (R, JAGS/Stan). Confirm with Prof. Brutti's page.",
     "1 Probability toolkit · 2 Likelihood + MLE · 3 CIs · 4 Tests · 5 Nonparametrics/KDE · 6 Bootstrap · 7 Monte Carlo · 8 Bayesian inference · 9 MCMC · 10 Model checking/comparison",
     "Wasserman, All of Statistics · ISLP · Hoff, A First Course in Bayesian Statistical Methods · McElreath, Statistical Rethinking (+ free lectures) · Efron & Hastie CASI (free)",
     "Now: keep up with homework and lectures. Exam-mode for FSL starts in May; this winter just build a strong base.",
     "Falling behind in semester 1 because the exam feels far away."),
]
for i, g in enumerate(guides):
    r = 4 + i
    for j, v in enumerate(g, 1):
        c = cg.cell(row=r, column=j, value=v); c.alignment = WRAP; c.border = BORDER
    cg.cell(row=r, column=1).fill = PatternFill("solid", fgColor=COURSES[g[0]]["color"]); cg.cell(row=r, column=1).font = Font(bold=True)
    cg.row_dimensions[r].height = 190

# ================================================================ TOPIC TRACKER
tt = wb.create_sheet("TOPIC TRACKER")
tt.sheet_view.showGridLines = False
tt["A1"] = "✅ TOPIC TRACKER — rate each topic after its session (1 = lost, 5 = could teach it)"; tt["A1"].font = Font(bold=True, size=14, color=NAVY)
header(tt, 3, ["Course", "Session", "Topic", "Type", "Planned date", "Confidence (from DAILY PLAN)", "Revisit?"], [8, 12, 44, 12, 13, 14, 14])
r = 4
for i, rr in enumerate(rows):
    if rr[2] in COURSES and rr[4] in (L, P, X, J):
        dr = 4 + i
        tt.cell(row=r, column=1, value=rr[2]).fill = PatternFill("solid", fgColor=COURSES[rr[2]]["color"])
        tt.cell(row=r, column=2, value=rr[3]); tt.cell(row=r, column=3, value=rr[5]); tt.cell(row=r, column=4, value=rr[4])
        c = tt.cell(row=r, column=5, value=rr[0]); c.number_format = "dd mmm"
        tt.cell(row=r, column=6, value=f"=IF('DAILY PLAN'!L{dr}=\"\",\"\",'DAILY PLAN'!L{dr})")
        tt.cell(row=r, column=7, value=f'=IF(F{r}="","",IF(F{r}<=2,"🔁 Redo",IF(F{r}=3,"Review","OK")))')
        for j in range(1, 8): tt.cell(row=r, column=j).border = BORDER
        r += 1
tt.freeze_panes = "A4"; tt.auto_filter.ref = f"A3:G{r-1}"

# ================================================================ MISTAKE LOG
ml = wb.create_sheet("MISTAKE LOG")
ml.sheet_view.showGridLines = False
ml["A1"] = "❌ MISTAKE LOG — the most valuable page before an exam"; ml["A1"].font = Font(bold=True, size=14, color=NAVY)
ml["A2"] = "Every wrong answer: what you did, why it was wrong, the correct rule. Re-quiz in the Sunday review until Fixed = 1."; ml["A2"].font = SUB
header(ml, 3, ["Date", "Course", "Session", "Question / topic", "My mistake", "Correct idea (1 line)", "Type (concept / calc / careless / time)", "Re-tested on", "Fixed (1)"], [11, 8, 11, 34, 34, 40, 18, 12, 9])
for r in range(4, 104):
    for j in range(1, 10):
        c = ml.cell(row=r, column=j); c.border = BORDER; c.fill = YELLOW if j in (1, 2, 3, 4, 5, 6, 7, 8, 9) else PatternFill()
    ml.cell(row=r, column=1).number_format = "dd mmm"; ml.cell(row=r, column=8).number_format = "dd mmm"

# ================================================================ EXAM SCORES
es = wb.create_sheet("MOCK SCORES")
es.sheet_view.showGridLines = False
es["A1"] = "📈 MOCK / PAST-EXAM SCORES — aim: steady rise, ≥ 24/30 before the real exam"; es["A1"].font = Font(bold=True, size=14, color=NAVY)
header(es, 3, ["Date", "Course", "Paper (year / mock #)", "Time used (min)", "Score", "Max", "Out of 30", "Weakest topic"], [11, 8, 26, 14, 8, 8, 10, 34])
for r in range(4, 34):
    for j in range(1, 9):
        es.cell(row=r, column=j).border = BORDER
        if j != 7: es.cell(row=r, column=j).fill = YELLOW
    es.cell(row=r, column=1).number_format = "dd mmm"
    es.cell(row=r, column=7, value=f'=IF(OR(E{r}="",F{r}=""),"",ROUND(E{r}/F{r}*30,1))')
es.conditional_formatting.add("G4:G33", CellIsRule(operator="greaterThanOrEqual", formula=["24"], fill=PatternFill("solid", fgColor="C6EFCE")))
es.conditional_formatting.add("G4:G33", CellIsRule(operator="lessThan", formula=["18"], fill=PatternFill("solid", fgColor="FFC7CE")))

# ================================================================ EXAM DAY
ed = wb.create_sheet("EXAM DAY")
ed.sheet_view.showGridLines = False
ed["A1"] = "🎯 EXAM-DAY CHECKLIST"; ed["A1"].font = Font(bold=True, size=14, color=NAVY)
items = [
    ("7 days before", "Booking confirmed on InfoStud? Room + time from the institutional email."),
    ("7 days before", "Practical part / homework submitted and accepted (FDS, OMDS project, AMDM homeworks)."),
    ("3 days before", "Last full timed mock. After that: only review, no new topics."),
    ("Day before", "Read your 2-page sheet + MISTAKE LOG. 20 rapid-fire questions in chat. Sleep 8 h."),
    ("Bag", "ID + student card (badge), 2 pens, allowed calculator (check rules), water, watch."),
    ("In the exam", "Read every question first (3 min). Start with the one you know best. Write the definition/statement before computing. Leave 10 min to check."),
    ("After", "Write down from memory what was asked → useful for the backup date and for future students."),
]
header(ed, 3, ["When", "What", "Done (1)"], [16, 100, 9])
for i, (a, b) in enumerate(items):
    for j, v in enumerate((a, b, None), 1):
        c = ed.cell(row=4 + i, column=j, value=v); c.border = BORDER; c.alignment = WRAP
    ed.cell(row=4 + i, column=3).fill = YELLOW

wb.save(OUT)
print("rows", len(rows), "last", last)
from collections import Counter
print(Counter(r[2] for r in rows))
print({k: len(v) for k, v in QUEUES.items()}, FALLBACK_N)
