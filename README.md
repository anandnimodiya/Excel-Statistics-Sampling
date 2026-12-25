📊 Statistical Sampling Techniques in Microsoft Excel

This repository contains practical implementations of fundamental Statistical Sampling Methods performed in Microsoft Excel on a student dataset of 200 records.

📁 Dataset Overview

• File Name: Sample Data (2) (1) (1) (1).xlsx
• Total Population (Sampling Data): 200 student records containing ID, Name, Age, Gender, Marks, and Stream.
• Sample Size (n): 30 students extracted for each sampling technique.

🧪 Sampling Techniques Implemented


1. Simple Random Sampling (Sheet1)

• Concept: Every student in the 200-record dataset has an equal, unbiased chance of being selected.
• Excel Process:
	• Generated random numbers using =RAND() and froze values via Paste Special > Values.
	• Sorted the dataset (Expand the selection) in ascending order and extracted the top 30 records.

2. Systematic Sampling (Sheet2)

• Concept: Selecting every \(k^{th}\) record from an ordered population at a fixed interval (k = 5).
• Excel Process:
	• Ordered the dataset sequentially by ID (1 to 200).
	• Created a cyclic counter column using =MOD(G2, 5) + 1.
	• Applied Data > Filter to isolate every 5th student and extracted 30 records.

3. Stratified Sampling (Sheet3)

• Concept: Dividing the population into distinct subgroups (Strata) based on Gender (Female and Male) to ensure balanced representation.
• Excel Process:
	• Assigned random numbers using =RAND() and froze values.
	• Used Custom / Advanced Sort with two levels: first by Gender and then by Random.
	• Extracted 15 random Female records and 15 random Male records to form a balanced sample of 30 students.

🛠️ Tools & Functions Used

• Microsoft Excel (macOS)
• Functions: RAND(), MOD()
• Features: Custom Multi-Level Sort, Data Filtering, Paste Special (Values)
