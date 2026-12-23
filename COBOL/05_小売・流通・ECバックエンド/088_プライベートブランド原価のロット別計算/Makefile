PROGRAM = SAMPLE_088

.PHONY: all run clean

all: $(PROGRAM)

$(PROGRAM): $(PROGRAM).cbl
	cobc -x -free -o $(PROGRAM) $(PROGRAM).cbl

run: $(PROGRAM)
	./$(PROGRAM)

clean:
	rm -f $(PROGRAM) sample_088_output.dat sample_088_report.dat
