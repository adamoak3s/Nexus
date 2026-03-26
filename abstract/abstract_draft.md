# Methylation Network Modules Associated with Schizophrenia

**Adam Oakes and Sharlee Climer, Ph.D.**
Department of Computer Science, University of Missouri – St. Louis

---

Schizophrenia is a complex psychiatric disorder with a strong genetic and epigenetic component. DNA methylation, an epigenetic modification that regulates gene expression, has been implicated in schizophrenia pathogenesis, yet the co-methylation architecture underlying this association remains poorly understood.

We analyzed genome-wide blood DNA methylation data from the Dublin cohort (GEO accession GSE147221), comprising 348 schizophrenia cases and 331 controls profiled on the Illumina HumanMethylation450 BeadChip (484,057 CpG probes). Individuals were split into discovery (n=456) and validation (n=223) sets, balanced for sex, age, and phenotype. We constructed co-methylation networks using the Duo algorithm, which identifies statistically significant pairwise associations via permutation testing. An initial approach using discretized expression values produced a dense network (16.7 million edges) with strong community structure but no modules associated with the phenotype. Switching to normalized continuous values yielded a sparser, more informative network. The top 1,001 edges were retained and decomposed into connected components via breadth-first search, producing 24 testable modules. Association testing using Youden's J statistic identified one significant module in discovery, which was subsequently validated in the independent held-out sample (odds ratio: 1.76, 95% CI: 1.04–3.00, p=0.047).

The validated module contains two CpG probes (cg13830619 and cg27502298) located on opposite strands of chromosome 12, overlapping SNP rs74192474 within a non-coding RNA region. These findings suggest a potential epigenetic locus warranting further investigation in the context of schizophrenia.
