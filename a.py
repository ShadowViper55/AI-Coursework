import math
import pandas
import random
from openpyxl.reader.excel import load_workbook
import matplotlib.pyplot as matplotlib
w = [18.879999999999995, 21.179999999999996, 22.95, 30.86, 48.28000000000001, 69.82, 87.50000000000001, 84.33, 58.65999999999999, 66.55, 61.25, 46.7, 39.460000000000015, 32.78, 29.129999999999995, 27.659999999999997, 27.159999999999997, 25.62, 23.949999999999996, 22.129999999999995, 20.28, 18.580000000000002, 18.11, 18.050000000000004, 18.26, 18.13, 19.88, 21.32, 21.32, 21.71, 25.150000000000002, 24.38, 21.76, 19.01, 17.25, 69.55, 54.79, 52.580000000000005, 66.0, 91.42000000000002, 74.81, 58.99000000000001, 50.42, 44.56000000000001, 42.510000000000005, 42.84, 49.600000000000016, 52.67000000000001, 45.330000000000005, 36.83, 33.239999999999995, 31.389999999999997, 28.85, 26.759999999999994, 25.889999999999993, 29.22, 30.079999999999995, 27.32999999999999, 26.480000000000004, 29.559999999999995, 38.89, 39.75000000000001, 39.420000000000016, 40.85, 38.01, 43.07, 46.38, 49.81000000000001, 46.05000000000001, 38.93, 34.02, 30.28, 27.850000000000005, 25.08, 23.31, 23.26, 20.729999999999997, 19.42, 18.4, 17.77, 17.29, 16.94, 16.52, 16.33, 17.87, 17.41, 16.910000000000004, 16.41, 15.390000000000004, 14.820000000000004, 14.869999999999997, 14.879999999999999, 16.84, 34.24999999999999, 24.36, 18.61, 17.85, 48.77000000000001, 35.72, 26.47, 23.78, 19.779999999999998, 36.92, 79.52, 42.63, 30.780000000000005, 25.429999999999993, 22.109999999999996, 19.42, 17.459999999999997, 16.54, 16.780000000000005, 18.09, 19.110000000000003, 17.79, 15.21, 14.009999999999998, 13.280000000000001, 13.030000000000001, 13.339999999999996, 13.399999999999995, 17.43, 16.83, 27.82999999999999, 28.699999999999992, 22.7, 22.79, 29.35, 34.53, 33.95, 22.37, 15.350000000000001, 13.490000000000002, 12.649999999999999, 10.77, 11.59, 16.58, 12.379999999999999, 10.47, 10.41, 11.459999999999999, 12.419999999999998, 10.309999999999999, 8.883000000000001, 8.469, 7.692000000000002, 8.196000000000002, 8.271, 7.796999999999998, 7.307999999999999, 7.858, 8.029999999999998, 7.5920000000000005, 7.200000000000003, 7.300999999999999, 7.64, 9.096, 8.008999999999999, 8.111999999999998, 8.743000000000002, 25.600000000000005, 34.36999999999999, 19.06, 12.779999999999998, 11.229999999999999, 9.980000000000002, 8.654, 7.911000000000002, 7.658000000000003, 7.172, 6.912000000000001, 7.047000000000001, 6.9399999999999995, 6.478, 6.009, 5.982000000000001, 5.672, 5.357, 5.321999999999999, 6.615000000000001, 6.829, 5.903, 5.732000000000001, 5.714, 11.009999999999998, 9.931000000000001, 9.123000000000001, 7.617000000000001, 6.872, 6.422, 5.958, 7.952000000000001, 7.691000000000002, 7.371, 13.39, 12.899999999999999, 9.586, 7.949000000000001, 7.109000000000002, 6.453000000000001, 6.105, 5.531000000000001, 5.647, 5.224000000000001, 5.266, 8.521, 14.879999999999999, 41.07, 33.38000000000001, 20.9, 14.129999999999999, 11.170000000000002, 10.040000000000001, 10.000000000000002, 9.021, 8.54, 8.07, 7.754, 7.4910000000000005, 7.281000000000001, 7.105999999999998, 7.0649999999999995, 6.878, 6.452, 6.339, 6.254, 6.127, 6.02, 6.131, 5.944000000000001, 5.901999999999999, 5.961000000000002, 5.918000000000001, 5.828, 5.828, 5.945, 5.9830000000000005, 5.956000000000001, 32.0, 18.31, 37.800000000000004, 36.52, 22.54, 16.22, 13.599999999999998, 12.07, 11.029999999999998, 9.606, 8.741000000000001, 8.164000000000001, 7.690000000000001, 7.715000000000001, 11.209999999999999, 17.71, 16.850000000000005, 23.62, 22.18, 37.13999999999999, 25.09, 16.65, 12.55, 34.69, 80.15, 67.79, 38.05, 24.680000000000003, 39.27, 37.38, 42.33000000000001, 59.85000000000001, 46.17000000000001, 39.790000000000006, 81.29, 45.83, 36.089999999999996, 27.910000000000004, 26.47, 31.630000000000006, 32.17, 26.12, 30.389999999999997, 26.0, 37.26, 73.56, 44.59000000000001, 37.21999999999999, 48.03000000000001, 39.460000000000015, 31.23, 27.669999999999995, 25.200000000000003, 22.72, 21.94, 27.139999999999997, 28.109999999999996, 58.839999999999996, 46.48, 39.75000000000001, 33.06, 29.519999999999996, 28.67, 29.310000000000002, 34.280000000000015, 39.420000000000016]
x = [19.834329165735774, 22.58030889156528, 23.467408253339638, 33.042506154378394, 50.35449033352242, 74.41379529898607, 97.23179901225095, 88.21508797992507, 58.804340369551404, 73.81568904634283, 62.90281309231836, 48.269630111791585, 40.28313503826903, 33.574861757797756, 30.218111005001834, 28.810391343509878, 28.569625057152265, 26.715376948524828, 24.83364315476921, 23.174042448545354, 21.235376857887772, 19.69769367885642, 19.270688146447686, 19.035010842562286, 18.967223314898064, 19.44868549150075, 21.7873277449814, 22.33632517134359, 21.968652451648005, 23.837107599213365, 28.141885244105318, 25.405710634301613, 22.136397189007862, 19.869413514610216, 18.308070808457938, 70.71746678290764, 53.82668949148665, 58.02273884983395, 74.09635306465152, 92.56716436190702, 78.24397173651772, 60.68209031747509, 51.46614216309342, 46.15207683449658, 44.11769704876963, 44.185766802335785, 53.50008487259531, 54.57993822876756, 45.738314135959186, 37.96272937649959, 33.929749988342856, 31.856884036026074, 29.921491348938734, 28.029217478625046, 27.283820768836385, 29.2628736255254, 29.52371907674227, 28.022912699817915, 28.027549661996545, 31.28455722083866, 42.1229357975776, 40.9357238573016, 39.906731748027326, 41.87748745928509, 39.36745557215453, 45.55868729909228, 48.56479590955315, 50.92619534712691, 48.02185740571328, 40.92300132041793, 36.57224113864812, 32.85700190839192, 30.28499408581627, 27.48092176014978, 25.912973889185157, 24.35736380526743, 22.356190684053722, 21.06959221472132, 20.219146517360308, 19.584460658308352, 19.165727648874313, 18.91765507432943, 18.318435169607596, 18.813831455774988, 19.99271822963966, 19.093645410222774, 18.561855535793203, 18.04430851040757, 16.957198747963186, 16.535321787925653, 16.90675215481904, 16.909659513864057, 18.001164097591467, 29.821137656105584, 27.64158928391858, 20.35441657818682, 18.32887536195061, 41.71998963506776, 38.0696173489242, 28.02839923723599, 24.956675518403486, 22.259813337179533, 35.941051443150386, 88.96913547937119, 44.539271711051256, 32.34638234462784, 26.291964189199618, 23.118154680929013, 20.80328081221752, 19.08476993283995, 18.156629735277292, 18.55244711136653, 20.406484953222282, 22.458623889980267, 19.864688468898734, 17.439954351462763, 16.147124603228225, 15.557587159107847, 15.268933226011331, 16.440242452410516, 15.586673372980997, 18.52475319372443, 19.710733898985158, 25.870104677027665, 30.033534569146664, 23.683950532576972, 24.850829402308527, 24.32201867899694, 33.429020765530524, 35.24258147540733, 25.165713297895202, 17.28509879873721, 15.307948814489713, 14.648957302591299, 13.590033255055019, 14.860670464171235, 17.572695229652105, 13.24793688442071, 12.217219096771274, 12.906842096958822, 11.838154666478392, 12.219280854515876, 11.840838495806555, 10.745771346192619, 10.095765076936727, 9.726102318091499, 9.406691786604453, 9.389832780544834, 9.299697421283856, 9.185638015350069, 9.049219586645485, 8.902913836172903, 8.632641601934303, 8.361304161574964, 8.358036250490407, 8.648888072127466, 9.694936391310733, 8.999644104703854, 10.969344526182068, 9.866959630149172, 19.680344317557747, 34.51834760128949, 21.00869863136556, 13.765386269420738, 12.635410910128222, 11.020457658570052, 9.879975779363306, 9.806928388449872, 9.400319358960822, 9.172855025201585, 8.374746691458425, 8.080352612631774, 7.861789670014871, 7.722294196479415, 7.497295437948328, 7.339152070359532, 7.063506257713517, 6.837814963781461, 6.667542508808711, 8.932410387998093, 7.982154374244764, 7.462957729216528, 7.071589552859869, 7.506129610548282, 8.412087268691124, 10.60428684322963, 8.893793324557706, 8.579503051070597, 7.6225686527550724, 7.347510397172298, 7.163846577345398, 9.205762837285215, 8.346074061818662, 8.270340442355309, 11.794718960160399, 13.753213450351485, 10.206699446683553, 8.653639482688408, 7.9572023736697775, 7.597243609045606, 7.2411124874852755, 7.009948176828718, 6.8194037131758645, 6.949223423410006, 7.012517403732809, 9.648777756278218, 11.17645843320452, 37.367834740276585, 33.741333784446134, 22.639435371605185, 14.972950297260173, 12.506048188365902, 11.598227823119197, 10.894272353999005, 10.727719633550858, 9.726139496601181, 9.104400878696653, 8.650809286821463, 8.38607524281603, 8.118866783564712, 7.91671531990655, 7.935622246935235, 7.690567937931069, 7.360791607211385, 7.196479896854557, 7.121349336484647, 7.006277107825456, 6.866482946160361, 7.043446328868292, 6.871450044539101, 7.077636877789819, 6.906002229837001, 6.841334964554188, 6.828648388557934, 7.003440001084061, 7.084822543536662, 7.580922621416644, 7.199149829439447, 35.03914943623705, 18.969709869668385, 29.058293915903555, 37.66798470113344, 23.67417008939054, 16.151396978432853, 14.0776271526892, 12.53504440360657, 11.36187172665014, 10.315897275106892, 9.810691097233343, 9.10315912132943, 8.851422270690033, 9.896875286282194, 11.076787753792434, 18.98518609334035, 18.374438683351695, 21.669932708482538, 24.17817336477513, 27.6397043729244, 29.81726450640159, 17.561211392017682, 13.963764804925543, 36.496923956123865, 82.04815210958935, 67.15363913309405, 41.15551866097545, 25.908358676663642, 36.012039988562805, 46.45954143298965, 44.668096397744165, 60.64980846044445, 47.54945317663022, 41.23428134158928, 90.8161439988204, 49.91482683273165, 38.26271536357618, 29.181268709035134, 27.189629014328098, 32.09741096420022, 31.793664962825627, 28.876435616418764, 29.743836771517323, 26.58261186560864, 38.27152263762878, 81.30887189426416, 46.32148339470268, 40.83380958062759, 54.22307400858858, 42.51998373752577, 34.170872415010145, 29.77196555457783, 27.1199696629244, 24.545030878733858, 25.5895390214932, 29.026121140858876, 29.49070555193743, 59.60589939146313, 45.406357174109836, 36.9339676408183, 31.172156205610815, 27.973971172621468, 27.68797035544939, 29.374924594967847, 36.73527951378988, 38.55198882186144]
for q in w:
    print(q)
print("----------------------------------------------")
for q in x:
    print(q)
input()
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