import math
import pandas
import random
from openpyxl.reader.excel import load_workbook
import matplotlib.pyplot as matplotlib

''' Reading data '''
# read all columns of data from the Excel sheet (Without the top header)
data = pandas.read_excel('Ouse93-96 - Student.xlsx', header=1, index_col=0)
# remove unnecessary headers
data.drop(data.columns[data.columns.str.contains('unnamed', case=False)], axis=1, inplace=True)
# get all headers
headers = list(data.columns.values)
numRows = len(data)
predictandHeader = None
print(headers)
print(list(range(0, len(headers))))
while predictandHeader not in list(range(0, len(headers))):
    predictandHeader = int(input("Choose the index of the predictand:"))
remainingHeaders = headers
predictandHeader = remainingHeaders.pop(predictandHeader)
inputChosen = False
chosenList = []
while not inputChosen:
    indexs = str(list(range(0, len(remainingHeaders))))
    print(remainingHeaders)
    print(indexs)
    chosen = input("Enter an index for an input node and type n to submit index:")
    if chosen == "n" and len(chosenList) > 0:
        inputChosen = True
    elif chosen.strip() and chosen in indexs:
        head = remainingHeaders.pop(int(chosen))
        chosenList.append(head)

chosenList.append(predictandHeader)
headers = chosenList
print(headers)
# get the min and max values of each column
means = data.mean()
stdDevs = data.std()

# detect outliers and drops rows
for header in headers:
    for index, value in data[header].items():
        if (value > means[header] + 2 * stdDevs[header]) or (value < means[header] - 2 * stdDevs[header]):
            data = data.drop(index)

maxValues = data.max()
minValues = data.min()

# convert timestamps to strings of y-m-d
data.index = data.index.strftime("%Y-%m-%d")
# turn into a dictionary
data = data.to_dict(orient='dict')
''' Manipulating Data '''


# standardise both input and output
def standardise(initial, minimum, maximum):
    # standardise between 0.9 and 0.1
    initial, minimum, maximum = initial, minimum, maximum
    return 0.8 * ((initial - minimum) / (maximum - minimum)) + 0.1


def destandardise(value, minimum, maximum):
    return ((value - 0.1) / 0.8) * (maximum - minimum) + minimum


for header in headers:
    minVal = minValues[header]
    maxVal = maxValues[header]
    for innerKey, value in data[header].items():
        data[header][innerKey] = standardise(value, minVal, maxVal)

trainingData = {header: {} for header in headers}
validationData = {header: {} for header in headers}
testData = {header: {} for header in headers}
for header in headers:
    dataSet = -1
    year = -1
    for date, value in data[header].items():
        # if the year does not match then change data set
        if date[0:4] != year:
            year = date[0:4]
            dataSet += 1
        # 2 years worth of data
        if dataSet == 0 or dataSet == 1:
            trainingData[header][date] = value
        elif dataSet == 2:
            validationData[header][date] = value
        else:
            testData[header][date] = value
trainingRows = len(trainingData[headers[-1]])
''' Functions for MLP'''


# s = sum of weight*bias
# function to calculate u value of a node
def activationFunction(x):
    if choice == 0:
        return 1 / (1 + math.exp(-x))
    elif choice == 1:
        return math.tanh(x)


# function to calculate delta to calculate new weight and biases
# w = w + ρδu where ρ = 0.1 (learning parameter)
def derivativeFunction(x):
    if choice == 0:
        return x * (1 - x)
    elif choice == 1:
        return 1 - (math.tanh(x) ** 2)


# ^ f'(s)

def weightedSum(nodes, targetIndex, bias):
    # targetIndex -> target node index
    # bias -> target node bias
    weightSum = 0
    for nd in nodes:
        weightSum += nd.weights[targetIndex] * nd.getUValue()
    weightSum += bias
    return weightSum


# back pass
# output cell: δ0 = (c-u0)f'(S0)
# hidden cell: δj = 𝑤(𝑗,𝑂) 𝛿𝑂 f’(Sj)
def deltaFunction(nde, output):
    derivative = derivativeFunction(nde.getUValue())
    decay = 0
    # calculates weight decay if true
    if weightDecay:
        decay = weightDecayFunction()
    # checks if it is an output cell
    if output:
        # set the new delta with decay added
        nde.setDelta((predictand - nde.getUValue() + decay) * derivative)
    else:
        nde.setDelta(nde.weights[0] * nodeList[-1][0].getDelta() * derivative)


# w*(i,j) = w(i,j) + p*delta(j)*ui
def backPassFunction(nde, inpt, index):
    newWeights = []
    # stores weight of bias/weights
    if not inpt:
        if nde.lastBias is not None and momentumToggle:
            momentum = alpha * (nde.bias - nde.lastBias)
        else:
            momentum = 0
        nde.setLastBias(nde.bias)
        nde.setBias(nde.getBias() + learningParameter * nde.getDelta() * 1 + momentum)
    for x in range(len(nde.weights)):
        if nde.lastWeight is not None and momentumToggle:
            momentum = alpha * (nde.weights[x] - nde.lastWeight[x])
        else:
            momentum = 0
        newWeights.append(nde.weights[x] + learningParameter * nodeList[index + 1][x].getDelta() * nde.getUValue()
                          + momentum)
    nde.setLastWeights(nde.weights)
    nde.setWeights(newWeights)


# calculates omega for weight decay
def weightDecayFunction():
    # count the number of weights and biases
    num = 0
    total = 0

    # Omega
    # sum all weights and biases
    for netLayer in nodeList:
        if nodeList.index(netLayer) != 0:
            for nd in netLayer:
                num += 1
                total += nd.bias ** 2
        for nd in netLayer:
            for weight in nd.weights:
                num += 1
                total += weight ** 2
    omega = 1 / (2 * num) * total

    beta = 1 / ((epoch + 1) * learningParameter)

    decay = omega * beta
    return decay


class node:
    def __init__(self, bias, u=None, weights=[]):
        self.weights = weights
        self.bias = bias
        self.u = u
        self.delta = 1
        self.lastBias = None
        self.lastWeight = None

    def getBias(self):
        return self.bias

    def setBias(self, bias):
        self.bias = bias

    def getWeight(self, index):
        return self.weights[index]

    def setWeights(self, weights):
        self.weights = weights

    def getUValue(self):
        return self.u

    def setUValue(self, u):
        self.u = u

    def getDelta(self):
        return self.delta

    def setDelta(self, delta):
        self.delta = delta

    def setLastWeights(self, weights):
        self.lastWeight = weights

    def setLastBias(self, bias):
        self.lastBias = bias


''' MLP '''


def validate():
    # validate after every full epoch
    global meanSquaredError
    errorList = []
    destandardisedErrorList = []
    for row in range(len(validationData[headers[-1]])):
        for nde in nodeList[0]:
            # change input value to next row
            nde.setBias(list(validationData[headers[nodeList[0].index(nde)]].values())[row])
            nde.setUValue(list(validationData[headers[nodeList[0].index(nde)]].values())[row])
        # change corrected value to next row of output
        predictand = list(validationData[headers[-1]].values())[row]
        # forward pass - calculating s and u values
        # hidden nodes
        for n in nodeList[1]:
            # input nodes, hidden nodes, specific hidden node and bias
            S = weightedSum(nodeList[0], nodeList[1].index(n), n.bias)
            u = activationFunction(S)
            n.setUValue(u)
        # output node
        S = weightedSum(nodeList[1], 0, outputNode.bias)
        u = activationFunction(S)
        outputNode.setUValue(u)
        errorList.append((predictand - outputNode.getUValue()) ** 2)
        destandardisedErrorList.append((destandardise(predictand, minValues[headers[-1]], maxValues[headers[-1]]) -
                                        destandardise(outputNode.getUValue(), minValues[headers[-1]],
                                                      maxValues[headers[-1]])) ** 2)
        modelledValues.append(destandardise(predictand, minValues[headers[-1]], maxValues[headers[-1]]))
        observedValues.append(destandardise(outputNode.getUValue(), minValues[headers[-1]], maxValues[headers[-1]]))
    if sum(errorList) / len(errorList) > meanSquaredError and epoch > 200:
        x = sum(errorList) / len(errorList)
        if earlyStopToggle:
            meanSquaredError = x
            mseList.append(sum(destandardisedErrorList) / len(destandardisedErrorList))
            return True
    else:
        x = sum(errorList) / len(errorList)
    meanSquaredError = x
    mseList.append(round(sum(destandardisedErrorList) / len(destandardisedErrorList), 5))


def test():
    # test run over data
    input("Testing")
    errorList = []
    relativeErrorList = []
    for row in range(len(testData[headers[-1]])):
        for n in nodeList[0]:
            # change input value to next row
            n.setBias(list(testData[headers[nodeList[0].index(n)]].values())[row])
            n.setUValue(list(testData[headers[nodeList[0].index(n)]].values())[row])
        # change corrected value to next row of output
        predictand = list(testData[headers[-1]].values())[row]
        # forward pass - calculating s and u values
        # hidden nodes
        for n in nodeList[1]:
            # input nodes, hidden nodes, specific hidden node and bias
            S = weightedSum(nodeList[0], nodeList[1].index(n), n.bias)
            u = activationFunction(S)
            n.setUValue(u)
        # output node
        S = weightedSum(nodeList[1], 0, outputNode.bias)
        u = activationFunction(S)
        outputNode.setUValue(u)
        modelledValues.append(destandardise(predictand, minValues[headers[-1]], maxValues[headers[-1]]))
        observedValues.append(destandardise(outputNode.getUValue(), minValues[headers[-1]], maxValues[headers[-1]]))
        errorList.append((destandardise(predictand, minValues[headers[-1]], maxValues[headers[-1]]) -
                          destandardise(outputNode.getUValue(), minValues[headers[-1]], maxValues[headers[-1]])) ** 2)
        relativeErrorList.append(((destandardise(predictand, minValues[headers[-1]], maxValues[headers[-1]])
                                   - destandardise(outputNode.getUValue(), minValues[headers[-1]],
                                                   maxValues[headers[-1]]))
                                  / destandardise(outputNode.getUValue(), minValues[headers[-1]],
                                                  maxValues[headers[-1]])) ** 2)

        print(f'expected: {round(float(destandardise(predictand, minValues[headers[-1]], maxValues[headers[-1]])), 4)} '
              f'output: {round(float(destandardise(outputNode.getUValue(), minValues[headers[-1]], maxValues[headers[-1]])), 4)}')
    MSE = round(sum(errorList) / len(errorList), 4)
    MRSE = round(sum(relativeErrorList) / len(relativeErrorList), 4)
    print("----------------------")
    print(round(sum(errorList), 4), round(len(errorList), 4))
    print(f'MSE: {MSE} RMSE: {round(math.sqrt(MSE), 4)} MRSE: {MRSE}')
    activationFun = ["Sigmoid", "Tanh()"]
    print(
        f'learning rate: {round(learningParameter, 4)} hidden nodes: {hiddenNodesCount} epochs ran: {epoch + 1}/{epochs}')
    save = {
        "Initial Learning Rate": initialLearningParameter,
        "learning Rate": round(learningParameter, 4),
        "hidden nodes": hiddenNodesCount,
        "activation function": activationFun[choice],
        "epochs ran": epoch + 1,
        "total epochs": epochs,
        "MSE": MSE,
        "RMSE": round(math.sqrt(MSE), 4),
        "MSRE": MRSE,
        "Momentum": momentumToggle,
        "Alpha": alpha,
        "Bold Driver": boldDriver,
        "Annealing": annealing,
        "Weight Decay": weightDecay,
        "Early Stop": earlyStopToggle
    }
    df = pandas.DataFrame([save])
    # Write to an Excel file
    wb = load_workbook("output.xlsx")
    ws = wb["Sheet1"]
    last_row = ws.max_row  # Get last row

    # Append without header, starting at the next row
    with pandas.ExcelWriter("output.xlsx", mode='a', engine='openpyxl', if_sheet_exists='overlay') as writer:
        df.to_excel(writer, sheet_name="Sheet1", index=False, header=False, startrow=last_row)

    matplotlib.figure(figsize=(8, 5))
    xAxis = list(range(1, len(mseList) + 1))
    matplotlib.plot(xAxis, mseList, linestyle='-', color='b', label='Error')

    # Labels and title
    matplotlib.xlabel('Epochs')
    matplotlib.ylabel('Error - Cumecs')
    matplotlib.title('Base MLP - Tanh(x)')
    matplotlib.legend()

    # Show the plot
    matplotlib.show()


''' Variables for MLP  '''
inputLength = len(headers) - 1
# weight range
spaceRange = [-2 / inputLength, 2 / inputLength]

# calculate hidden node range
# 1 input hidden node is too little
if inputLength > 2:
    hiddenNodeRange = [max(math.floor(inputLength / 2), 2), 2 * inputLength]
else:
    hiddenNodeRange = [2, 5]

''' Upgrades '''
# momentum
alpha = -1
momentumToggle = True

# bold driver
boldDriver = True
currentLoss = 0
previousLoss = None

# annealing
annealing = False

# weight decay
weightDecay = True

# early stop
earlyStopToggle = True
# variable to tell MLP when to stop
earlyStop = False
# variable to stop it from stopping too early
earlyStopCount = 0

''' nodes of the MLP '''
# Array to hold: input nodes, hidden nodes and output node
nodeList = [[], [], []]
hiddenNodesCount = -1
learningParameter = -1
while (hiddenNodesCount < hiddenNodeRange[0]) or (hiddenNodesCount > hiddenNodeRange[1]):
    hiddenNodesCount = int(input("How many hidden nodes " + str(hiddenNodeRange) + ": "))
# input nodes
for inputNode in range(inputLength):
    weightList = []
    for x in range(hiddenNodesCount):
        weightList.append(random.uniform(spaceRange[0], spaceRange[1]))
    firstInput = list(trainingData[headers[inputNode]].values())[0]
    nodeList[0].append(node(firstInput, firstInput, weights=weightList))

# hidden nodes
for hiddenNode in range(hiddenNodesCount):
    nodeList[1].append(node(random.uniform(spaceRange[0], spaceRange[1]),
                            weights=[random.uniform(spaceRange[0], spaceRange[1])]))
# output node
nodeList[2].append(node(random.uniform(spaceRange[0], spaceRange[1])))
predictand = list(trainingData[headers[-1]].values())[0]
# number of epochs ran

''' initialise settings '''
epochs = -1
choice = -1
while epochs < 0 and learningParameter < 0 and alpha < 0 and choice not in [1, 2]:
    if epochs < 0:
        epochs = int(input("How many epochs:"))
    if learningParameter < 0:
        learningParameter = float(input("Set a learning Parameter (>0):"))
    if alpha < 0:
        alpha = float(input("Set an momentum alpha:"))
    if choice not in [1, 2]:
        choice = int(input("Choose an activation function:[0]sigmoid [1]tanh()"))

outputNode = nodeList[-1][0]
meanSquaredError = -1
initialLearningParameter = learningParameter
observedValues = []
modelledValues = []
mseList = []

for epoch in range(epochs):
    if earlyStop:
        earlyStopCount += 1
        if earlyStopCount > 2:
            print("stop")
            break
        else:
            earlyStop = False
    for row in range(trainingRows):
        for nde in nodeList[0]:
            # change input value to next row
            nde.setBias(list(trainingData[headers[nodeList[0].index(nde)]].values())[row])
            nde.setUValue(list(trainingData[headers[nodeList[0].index(nde)]].values())[row])
        # change corrected value to next row of output
        predictand = list(trainingData[headers[-1]].values())[row]
        # forward pass - calculating s and u values
        # hidden nodes
        for n in nodeList[1]:
            # input nodes, hidden nodes, specific hidden node and bias
            S = weightedSum(nodeList[0], nodeList[1].index(n), n.bias)
            u = activationFunction(S)
            n.setUValue(u)
        # output node
        S = weightedSum(nodeList[1], 0, outputNode.bias)
        u = activationFunction(S)
        outputNode.setUValue(u)
        # backward pass - updating bias and weights
        # calculate delta value
        for layer in reversed(nodeList[1:]):
            isOutputLayer = False
            if nodeList.index(layer) == len(nodeList) - 1:
                isOutputLayer = True
            for node in layer:
                deltaFunction(node, isOutputLayer)

        # update bias and weights
        for layer in nodeList:
            index = nodeList.index(layer)
            if index == 0:
                isInputLayer = True
            else:
                isInputLayer = False
            for node in layer:
                backPassFunction(node, isInputLayer, index)
    # bold driver
    if boldDriver:
        # predictand = wanted
        currentLoss = (predictand - nodeList[-1][0].getUValue())
        if (previousLoss is not None) and ((epoch + 1) % 1000 == 0):
            if previousLoss != 0:
                percentageChange = abs(previousLoss - currentLoss) / previousLoss
            else:
                percentageChange = 0
            # checks if percentage change greater than 4%
            # 0.2 and 0.02 are max and minimum
            if currentLoss < previousLoss:
                learningParameter = min(1.05 * learningParameter, 0.5)
            elif percentageChange > 0.04:
                learningParameter = max(0.7 * learningParameter, 0.01)
        previousLoss = currentLoss
    elif annealing:
        learningParameter = 0.01 + (0.1 - 0.01) * (1 - (1 / (1 + (math.e ** (10 - (20 * (epoch + 1) / epochs))))))
    earlyStop = validate()

test()